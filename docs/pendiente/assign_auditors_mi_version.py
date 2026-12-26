#!/usr/bin/env python3
"""
assign_auditors.py
-------------------
Motor de asignación de auditorías por cercanía geográfica.

Para cada auditor (en el orden definido en config/auditores.json), en cada
turno (AM/PM) se elige SIEMPRE la actividad disponible más cercana -- por
distancia (haversine) únicamente. AM: cercana a la ubicación base del
auditor. PM: cercana a la actividad AM recién asignada (o a la base del
auditor si no hubo AM).

Historial de la regla de prioridad por Grupo (columna "Grupo",
G1/G2/G3, cruzada en reduce_export.py contra Lista_ET_CALIDAD.xlsx):
  - 31/08/2026: Valeria pidió priorizar Grupo G2/G3 antes que la
    cercanía (de las G2/G3 disponibles, la más cercana; si no había
    ninguna, se caía al resto del pool).
  - 02/09/2026: Valeria pidió que el reemplazo manual (JS del propio
    dashboard) ya NO priorice Grupo, solo cercanía -- eso se aplicó en
    `dashboard/index.html` (`asignarAuditoresJS`) pero había quedado
    pendiente sincronizar este script Python con el mismo criterio.
  - 07/09/2026: sincronizado -- este script ya NO prioriza Grupo, para
    que ambos motores (Python y JS del dashboard) den siempre el mismo
    resultado. La columna "Grupo" se sigue calculando y mostrando (es
    dato informativo en la tabla/Detalle), solo dejó de influir en el
    orden de asignación.

  - 29/09/2026: la exclusion de tecnicos ALFA por umbral mensual se
    reemplaza por una PRIORIZACION por conteo de auditorias del ET (BETA y
    ALFA por igual): entre las actividades disponibles se elige primero la
    de los ET con MENOS auditorias en el mes en curso y, a igual conteo, la
    mas cercana. Ya no se excluye a nadie. El conteo es por ID WO distinto
    (mismo criterio que el cruce Formulario x Base OFSC de Power BI).

  - 07/10/2026: ademas del conteo del mes en curso, los 4 ET MAS auditados (desde el 22/10/2026 son los 5)
    del MES ANTERIOR pasan a ULTIMA prioridad: solo se les asigna si no
    queda ninguna actividad de otro ET disponible en ese turno. Orden de
    eleccion: (1) ET que NO estan en el top 5 del mes anterior, (2) de esos,
    los de menos auditorias este mes, (3) a igual conteo, el mas cercano.
    Si hay empate en el 4to lugar se desempata por nombre (orden alfabetico).
  - 07/10/2026: el top 5 del mes anterior se evalua PRIMERO (ultima opcion);
    dentro de los demas, los ET sin ninguna auditoria en el mes en curso van
    primero, luego los de menos auditorias y a igual conteo el mas cercano.

  - 22/10/2026: la ultima prioridad pasa del top 4 al TOP 5 de ET mas auditados
    del mes anterior (parametro n de top_auditados_mes_anterior).
  - 22/10/2026: SUPERVISORES con asignacion automatica solo por UBICACION
    (config/supervisores.json). Van DESPUES de los inspectores (que eligen
    con todos los criterios de arriba): cada supervisor toma 1 actividad por
    turno, la mas cercana a su base (PM: a su actividad AM). La 2.a casilla del
    turno queda libre para asignarla a mano. Los supervisores no llevan backup
    y los backups se calculan al final con lo que queda libre. Un supervisor
    sin coordenadas en el JSON no se asigna automaticamente.

  - 24/10/2026: los SUPERVISORES pasan a elegir ANTES que los inspectores, con
    prioridades (maqueta "Panel Calidad Calidad - Supervisores"): P1 ET nuevos
    (standby), P2 ET criticos (config/et_criticos.json), P3 ET reservados
    (config/et_reservados.json) y P4 zona (config/zonas_supervisores.json; sin
    distritos cargados = la mas cercana a su base). Un ET separado para un
    supervisor ya no lo puede tomar ningun inspector. Cada decision queda en la
    hoja "Bitacora" del Excel y en el log de GitHub Actions. Ver el bloque
    "Prioridades de SUPERVISORES" mas abajo.

Es un algoritmo "greedy" (voraz): el primer auditor de la lista tiene
prioridad de elegir. Si necesitas una asignación globalmente óptima (que
minimice la distancia total de todos los auditores en conjunto, no solo la
de cada uno individualmente) o quieres más de 1 auditoría por turno,
avísame y lo ajustamos.

Uso:
    python scripts/assign_auditors.py \
        --entrada "ActividadesCALIDAD_CAMPO_27_08_26_reducido.xlsx" \
        --auditores config/auditores.json \
        --salida data/output/asignacion_2026-08-27.xlsx
"""
from __future__ import annotations

import argparse
import calendar
import json
import math
import sys
import unicodedata
from dataclasses import dataclass, field
from datetime import datetime, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

import pandas as pd

COL_NOMBRE = "Nombre"
COL_DIRECCION = "Dirección"
COL_INTERVALO = "Intervalo de tiempo"
COL_OT = "Orden de trabajo"
COL_PRODUCTO = "Producto/Plan contratado"
COL_COORD = "Coordenadas"
COL_DISTRITO = "Distrito"
COL_AUDITOR = "Auditor"
COL_ESTADO = "Estado de actividad"  # opcional -- ver cargar_actividades()
COL_ESPECIALISTA = "Especialista Técnico"  # opcional -- tecnico OFSC del dia (columna "Recurso" del export)
COL_GRUPO = "Grupo"  # opcional -- G1/G2/G3, cruzado en reduce_export.py contra Lista_ET_CALIDAD.xlsx.
# Dato informativo desde el 07/09/2026 -- ya NO se usa para priorizar (ver docstring arriba).

REQUIRED_COLS = [
    COL_NOMBRE, COL_DIRECCION, COL_INTERVALO, COL_OT,
    COL_PRODUCTO, COL_COORD, COL_DISTRITO, COL_AUDITOR,
]

FORMULARIO_JSON_DEFAULT = Path(__file__).resolve().parent.parent / "data" / "output" / "formulario_auditoria.json"


# ---------------------------------------------------------------------------
# Priorizacion por conteo de auditorias del ET (Valeria, 29/09/2026): antes
# (14-17/09/2026) se EXCLUIA a los tecnicos ALFA con 4+ auditorias en el mes.
# Ahora no se excluye a nadie: se prioriza a los ET con MENOS auditorias en
# el mes calendario en curso (hora de Lima), tanto de BETA como de ALFA, y a
# igual conteo gana la actividad mas cercana. El conteo es por ID WO
# distinto (una misma instalacion auditada 2 veces cuenta 1 vez); si la
# auditoria no trae ID WO (hoja vieja del Formulario) se usa la OT.
# ---------------------------------------------------------------------------

# Estados de OFSC que significan que la actividad ya no va a pasar (Valeria,
# 17/09/2026: "en caso sea cancelada o reprogramada... deberiamos quitar esas
# ordenes tambien de la parte inferior de la tabla para no reasignar a alguna
# cancelada"). Antes (31/08/2026) solo se excluía "cancelada"; ahora también
# "suspendida" y "reprogramada" -- mismo criterio que ya usa
# scraper/verificar_cortes.py (ESTADOS_INVALIDOS) para el corte AM/mediodía.
ESTADOS_NO_ASIGNABLES = {"cancelada", "suspendida", "reprogramada"}


def _sin_tildes(s: str) -> str:
    return unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode("ascii")


def _limpiar_prefijo_socio(s: str) -> str:
    for p in ("BETA_", "ALFA_"):
        if s.upper().startswith(p):
            return s[len(p):].strip()
    return s


def mismo_tecnico(nombre_a: str, nombre_b: str) -> bool:
    ta = _sin_tildes(_limpiar_prefijo_socio(nombre_a)).upper().split()
    tb = _sin_tildes(_limpiar_prefijo_socio(nombre_b)).upper().split()
    if not ta or not tb or ta[0] != tb[0]:
        return False
    return any(t in tb for t in ta[1:]) or any(t in ta for t in tb[1:])


def clave_auditoria(a: dict) -> str:
    """Identifica una instalacion auditada: ID WO si viene, si no la OT."""
    id_wo = str(a.get("id_wo") or "").strip()
    return f"WO:{id_wo}" if id_wo else f"OT:{str(a.get('ot') or '').strip()}"


def conteo_auditorias_por_tecnico_mes(ruta_formulario_json: Path) -> dict[str, int]:
    """Lee data/output/formulario_auditoria.json (lo arma
    build_dashboard_data.py y lo sube a este mismo repo) y devuelve
    {tecnico: auditorias del mes en curso (hora de Lima)}, contando ID WO
    distintos por tecnico, de BETA y ALFA. {} si el archivo todavia no
    existe -- entonces nadie tiene prioridad y se asigna solo por cercania."""
    if not ruta_formulario_json.exists():
        return {}
    datos = json.loads(ruta_formulario_json.read_text(encoding="utf-8"))
    mes_actual = datetime.now(ZoneInfo("America/Lima")).strftime("%Y-%m")
    vistos: dict[str, set[str]] = {}
    for a in datos.get("auditorias", []):
        recurso = a.get("recurso")
        if not recurso:
            continue
        if not str(a.get("fecha_iso") or "").startswith(mes_actual):
            continue
        vistos.setdefault(recurso, set()).add(clave_auditoria(a))
    return {r: len(claves) for r, claves in vistos.items()}


def top_auditados_mes_anterior(ruta_formulario_json: Path, n: int = 5) -> list[str]:
    """Los n ET con mas auditorias (ID WO distintos) en el MES ANTERIOR (hora de
    Lima), de BETA y ALFA. [] si el archivo no existe o no hay datos de ese mes.
    Empate en el ultimo lugar: se desempata por nombre."""
    if not ruta_formulario_json.exists():
        return []
    datos = json.loads(ruta_formulario_json.read_text(encoding="utf-8"))
    hoy = datetime.now(ZoneInfo("America/Lima"))
    anio, mes = (hoy.year - 1, 12) if hoy.month == 1 else (hoy.year, hoy.month - 1)
    mes_ant = f"{anio:04d}-{mes:02d}"
    vistos: dict[str, set[str]] = {}
    for a in datos.get("auditorias", []):
        recurso = a.get("recurso")
        if not recurso or not str(a.get("fecha_iso") or "").startswith(mes_ant):
            continue
        vistos.setdefault(recurso, set()).add(clave_auditoria(a))
    ranking = sorted(vistos.items(), key=lambda kv: (-len(kv[1]), kv[0]))
    return [r for r, _ in ranking[:n]]


def es_top_mes_anterior(especialista: str, top_prev: list[str]) -> bool:
    if not str(especialista or "").strip():
        return False
    return any(mismo_tecnico(str(especialista), t) for t in top_prev)


def auditorias_del_tecnico(especialista: str, conteo: dict[str, int]) -> int:
    """Auditorias del mes del ET de una actividad (0 si no aparece). El nombre
    del export de OFSC no siempre viene igual que 'recurso' del Formulario
    (prefijo de socio, formato corto), asi que se empareja con
    mismo_tecnico(); si hay mas de una coincidencia se toma la mayor."""
    if not str(especialista or "").strip():
        return 0
    return max((n for nombre, n in conteo.items() if mismo_tecnico(str(especialista), nombre)), default=0)


def haversine_km(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    """Distancia en línea recta entre dos coordenadas (km)."""
    r = 6371.0088
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dphi = math.radians(lat2 - lat1)
    dlambda = math.radians(lon2 - lon1)
    a = math.sin(dphi / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dlambda / 2) ** 2
    return 2 * r * math.asin(math.sqrt(a))


def parse_coordenadas(valor: str) -> tuple[float, float] | None:
    """'Coordenadas' viene como 'lat,lon' (ej. '-12.04640,-77.04280')."""
    if not isinstance(valor, str) or "," not in valor:
        return None
    try:
        lat_str, lon_str = valor.split(",", 1)
        return float(lat_str.strip()), float(lon_str.strip())
    except ValueError:
        return None


# Rango aproximado de Peru (mismo que scripts/exportar_json_dashboard.py).
_LAT_MIN, _LAT_MAX, _LON_MIN, _LON_MAX = -18.5, 0.5, -82.0, -68.0


def _en_peru(lat: float, lon: float) -> bool:
    return _LAT_MIN <= lat <= _LAT_MAX and _LON_MIN <= lon <= _LON_MAX


def coordenadas_peru(c: tuple[float, float] | None) -> tuple[float, float] | None:
    """26/10/2026: una orden con coordenadas fuera de Peru (ej. a 8087 km) se asigno a Mateo Rojas
    en PM. Si estan invertidas (lon,lat) se corrigen; si siguen fuera de Peru se tratan como
    SIN coordenadas: no se asignan solas (quedan para asignacion manual)."""
    if not c:
        return None
    lat, lon = c
    if _en_peru(lat, lon):
        return lat, lon
    if _en_peru(lon, lat):
        return lon, lat
    return None


def turno(intervalo: str) -> str | None:
    if not isinstance(intervalo, str):
        return None
    s = intervalo.strip().upper()
    if s.startswith("AM"):
        return "AM"
    if s.startswith("PM"):
        return "PM"
    return None


@dataclass
class Auditor:
    nombre: str
    lat: float
    lon: float
    asignaciones: list[dict] = field(default_factory=list)


def cargar_auditores(path: Path) -> list[Auditor]:
    data = json.loads(path.read_text(encoding="utf-8"))
    auditores = [Auditor(nombre=a["nombre"], lat=float(a["lat"]), lon=float(a["lon"]))
                 for a in data["auditores"]]
    if not auditores:
        raise ValueError("El archivo de auditores no tiene ningún auditor.")
    return auditores


def cargar_supervisores(path: Path) -> list[Auditor]:
    """config/supervisores.json -> supervisores CON coordenadas (los que tienen
    lat/lon en null se omiten: quedan solo para asignacion manual). Si el archivo
    no existe, no hay supervisores automaticos."""
    if not path.exists():
        return []
    data = json.loads(path.read_text(encoding="utf-8"))
    sups = []
    for s in data.get("supervisores", []):
        lat, lon = s.get("lat"), s.get("lon")
        if lat is None or lon is None:
            continue
        try:
            sups.append(Auditor(nombre=s["name"], lat=float(lat), lon=float(lon)))
        except (KeyError, TypeError, ValueError):
            continue
    return sups


def cargar_actividades(path: Path) -> pd.DataFrame:
    df = pd.read_excel(path, engine="openpyxl")
    faltantes = [c for c in REQUIRED_COLS if c not in df.columns]
    if faltantes:
        raise ValueError(
            f"Al archivo de entrada le faltan columnas esperadas: {faltantes}. "
            f"¿Es el formato 'reducido' (8 columnas)?"
        )

    # Normaliza la columna Auditor: celdas vacías/NaN -> "" para poder comparar
    df[COL_AUDITOR] = df[COL_AUDITOR].apply(
        lambda v: v.strip() if isinstance(v, str) else ""
    )

    df["_lat"] = None
    df["_lon"] = None
    df["_turno"] = df[COL_INTERVALO].apply(turno)

    coords_ok = 0
    for idx, row in df.iterrows():
        c = coordenadas_peru(parse_coordenadas(row[COL_COORD]))
        if c:
            df.at[idx, "_lat"], df.at[idx, "_lon"] = c
            coords_ok += 1

    if coords_ok == 0:
        raise ValueError(
            "Ninguna fila tiene coordenadas válidas en la columna 'Coordenadas' "
            "(se espera el formato 'lat,lon')."
        )

    # Ya trae un Auditor asignado (no vacío) -> se respeta, no se toca ni se reasigna
    df["_ya_asignado"] = df[COL_AUDITOR] != ""

    # Una actividad cancelada/suspendida/reprogramada nunca se asigna a un
    # auditor (Valeria, 31/08/2026 y 17/09/2026, ver ESTADOS_NO_ASIGNABLES),
    # aunque siga apareciendo en la lista para que se vea. Si el archivo de
    # entrada no trae la columna "Estado de actividad" (formato reducido
    # viejo de 8 columnas), no se puede saber -> se trata como asignable
    # para no romper archivos anteriores. El nombre de la columna interna
    # sigue siendo "_cancelada" para no tocar el resto del script -- ahora
    # cubre los 3 estados, no solo "cancelada".
    if COL_ESTADO in df.columns:
        df["_cancelada"] = df[COL_ESTADO].astype(str).str.strip().str.lower().isin(ESTADOS_NO_ASIGNABLES)
    else:
        df["_cancelada"] = False

    return df


# ---------------------------------------------------------------------------
# Prioridades de SUPERVISORES (24/10/2026, segun maqueta "Panel Calidad Calidad
# - Supervisores"). Los supervisores eligen ANTES que los inspectores:
#   P1 ET nuevos ........ en STANDBY (no se aplica, solo se anota en la bitacora)
#   P2 ET criticos ...... config/et_criticos.json -- el ET en seguimiento vigente
#                         queda separado para el supervisor de la zona de su 1.a
#                         orden del dia (si ninguna zona lo cubre: el supervisor
#                         mas cercano a esa orden, dentro de su alcance).
#   P3 ET reservados .... config/et_reservados.json -- el supervisor eligio
#                         acompanar a ese ET en esa fecha exacta.
#   P4 Zona ............. config/zonas_supervisores.json -- 1 tarea AM y 1 PM,
#                         la mas cercana dentro de sus distritos. Supervisor sin
#                         distritos cargados: la mas cercana a su base (como
#                         antes). Si en su zona no queda nada, tambien se cae a
#                         la mas cercana (queda anotado).
# Cada supervisor recibe 1 tarea automatica por turno. Un ET que queda con un
# supervisor ("separado") no lo puede tomar ningun inspector: sus otras ordenes
# del dia quedan libres solo para ese supervisor (las anade a mano).
# Despues eligen los inspectores, con sus reglas de siempre (ver docstring).
# ---------------------------------------------------------------------------
STANDBY_ET_NUEVOS = True
CONFIG_DIR = Path(__file__).resolve().parent.parent / "config"


def partner_de(especialista) -> str | None:
    """'ALFA_xxx' -> 'ALFA', 'BETA_xxx' -> 'BETA'. Colas sin tecnico ('CALIDAD_CAMPO',
    'ALFA Norte', vacio) -> None: no son un ET identificable."""
    s = _sin_tildes(str(especialista or "")).strip().upper()
    if s.startswith("ALFA_"):
        return "ALFA"
    if s.startswith("BETA_"):
        return "BETA"
    return None


def _norm_distrito(s) -> str:
    return " ".join(_sin_tildes(str(s or "")).upper().replace("Ñ", "N").split())


def _leer_json(path: Path, defecto):
    if not path.exists():
        return defecto
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (ValueError, OSError) as e:
        print(f"Aviso: no se pudo leer {path.name} ({e}); se ignora.")
        return defecto


def cargar_zonas(path: Path) -> dict[str, dict]:
    """{nombre supervisor: {"distritos": set normalizado, "alcance": Todos|ALFA|BETA}}"""
    data = _leer_json(path, {})
    zonas = {}
    for nombre, z in (data.get("supervisores") or {}).items():
        if nombre.startswith("_") or not isinstance(z, dict):
            continue
        alcance = str(z.get("alcance") or "Todos").strip().upper()
        alcance = {"TODOS": "Todos", "ALFA": "ALFA", "BETA": "BETA"}.get(alcance, "Todos")
        zonas[nombre] = {"distritos": {_norm_distrito(d) for d in z.get("distritos") or [] if str(d).strip()},
                         "alcance": alcance}
    return zonas


def _calc_hasta(desde: str, n: int, unidad: str) -> str:
    d = datetime.strptime(desde, "%Y-%m-%d")
    unidad = (unidad or "dias").lower()
    if unidad.startswith("mes"):
        mes = d.month - 1 + n
        anio, mes = d.year + mes // 12, mes % 12 + 1
        dia = min(d.day, calendar.monthrange(anio, mes)[1])
        fin = d.replace(year=anio, month=mes, day=dia)
    else:
        dias = {"dias": 1, "semanas": 7, "quincenas": 15}.get(unidad.rstrip("s") + "s", 1)
        fin = d + timedelta(days=dias * n)
    return (fin - timedelta(days=1)).strftime("%Y-%m-%d")


def cargar_criticos(path: Path, fecha: str) -> tuple[list[dict], list[str]]:
    """ET criticos VIGENTES en la fecha de la agenda + notas para la bitacora."""
    data = _leer_json(path, {})
    vigentes, notas = [], []
    for c in data.get("criticos") or []:
        et = str(c.get("et") or "").strip()
        if not et:
            continue
        if str(c.get("estado") or "activo").lower() == "cerrado":
            continue
        try:
            desde = str(c.get("desde"))
            hasta = str(c.get("hasta_extendido") or "") or _calc_hasta(desde, int(c.get("n") or 1), str(c.get("unidad") or "dias"))
        except (ValueError, TypeError):
            notas.append(f"{et}: fechas mal escritas en et_criticos.json, se ignora.")
            continue
        if fecha < desde:
            notas.append(f"{et}: su seguimiento empieza el {desde}, todavia no aplica.")
            continue
        if fecha > hasta:
            notas.append(f"{et}: su seguimiento vencio el {hasta}, ya no tiene prioridad.")
            continue
        vigentes.append({**c, "et": et, "hasta": hasta})
    return vigentes, notas


def cargar_reservas(path: Path, fecha: str) -> list[dict]:
    """Reservas cuya fecha es exactamente la de la agenda."""
    data = _leer_json(path, {})
    return [r for r in data.get("reservas") or []
            if str(r.get("fecha") or "") == fecha and str(r.get("et") or "").strip()
            and str(r.get("supervisor") or "").strip()]


def asignar(
    df: pd.DataFrame, auditores: list[Auditor], conteo_tecnicos: dict[str, int] | None = None,
    top_prev: list[str] | None = None, supervisores: list[Auditor] | None = None,
    fecha: str | None = None, zonas: dict | None = None, criticos: list[dict] | None = None,
    reservas: list[dict] | None = None, notas_criticos: list[str] | None = None,
) -> tuple[pd.DataFrame, list[dict], list[dict]]:
    df = df.copy()
    conteo_tecnicos = conteo_tecnicos or {}
    top_prev = top_prev or []
    supervisores = supervisores or []
    zonas = zonas or {}
    criticos = criticos or []
    reservas = reservas or []
    sup_por_nombre = {s.nombre: s for s in supervisores}

    tiene_esp = COL_ESPECIALISTA in df.columns
    df["_et"] = df[COL_ESPECIALISTA].astype(str).str.strip() if tiene_esp else ""
    df["_partner"] = df["_et"].apply(partner_de) if tiene_esp else None
    df["_distrito_n"] = df[COL_DISTRITO].apply(_norm_distrito)
    df["_top_prev"] = df["_et"].apply(lambda esp: es_top_mes_anterior(esp, top_prev)) if tiene_esp else False
    df["_n_aud"] = df["_et"].apply(lambda esp: auditorias_del_tecnico(esp, conteo_tecnicos)) if tiene_esp else 0
    df["Motivo asignacion"] = ""
    df["Reservada para"] = ""

    disponibles_mask = (
        (~df["_ya_asignado"]) & (~df["_cancelada"]) & df["_lat"].notna() & df["_turno"].notna()
    )

    avisos: list[dict] = []
    bitacora: list[dict] = []
    hay_grupo = COL_GRUPO in df.columns

    def log(paso: str, tipo: str, txt: str) -> None:
        bitacora.append({"paso": paso, "tipo": tipo, "texto": txt})

    # ET (por fila) -> supervisor que lo tiene separado
    et_de_sup: dict[str, str] = {}   # clave = nombre exacto del ET en el export

    def sup_del_et(et: str) -> str | None:
        if not et or partner_de(et) is None:
            return None
        for e, s in et_de_sup.items():
            if mismo_tecnico(e, et):
                return s
        return None

    def libre(i) -> bool:
        return bool(disponibles_mask.at[i]) and df.at[i, COL_AUDITOR] == "" and df.at[i, "Reservada para"] == ""

    def tiene_turno(persona: Auditor, t: str) -> bool:
        return any(a["turno"] == t for a in persona.asignaciones)

    def alcanza(sup: Auditor, i) -> bool:
        alcance = zonas.get(sup.nombre, {}).get("alcance", "Todos")
        return alcance == "Todos" or df.at[i, "_partner"] == alcance

    def en_zona(sup: Auditor, i) -> bool:
        return df.at[i, "_distrito_n"] in zonas.get(sup.nombre, {}).get("distritos", set())

    def registrar(persona: Auditor, i, dist: float | None, motivo: str) -> None:
        df.at[i, COL_AUDITOR] = persona.nombre
        df.at[i, "Motivo asignacion"] = motivo
        persona.asignaciones.append({
            "turno": df.at[i, "_turno"],
            "orden_trabajo": df.at[i, COL_OT],
            "cliente": df.at[i, COL_NOMBRE],
            "distrito": df.at[i, COL_DISTRITO],
            "direccion": df.at[i, COL_DIRECCION],
            "distancia_km": round(dist, 2) if dist is not None else "",
            "grupo": df.at[i, COL_GRUPO] if hay_grupo else "",
            "aud_et": int(df.at[i, "_n_aud"]),
            "motivo": motivo,
            "_idx": i,
        })

    def referencia(persona: Auditor, t: str) -> tuple[float, float]:
        # AM: desde su base. PM: desde su tarea AM (o su base si no tuvo AM).
        if t == "PM":
            for a in persona.asignaciones:
                if a["turno"] == "AM":
                    return df.at[a["_idx"], "_lat"], df.at[a["_idx"], "_lon"]
        return persona.lat, persona.lon

    def responsable(i) -> tuple[Auditor | None, str]:
        """Supervisor a cargo de la orden i: el de la zona del distrito (dentro de
        su alcance; si hay 2, el que tenga menos tareas). Si ninguna zona la cubre,
        el supervisor mas cercano a la orden dentro de su alcance."""
        cand = [s for s in supervisores if en_zona(s, i) and alcanza(s, i)]
        if cand:
            return min(cand, key=lambda s: len(s.asignaciones)), "su zona"
        cand = [s for s in supervisores if alcanza(s, i)]
        if not cand:
            return None, ""
        s = min(cand, key=lambda s: haversine_km(s.lat, s.lon, df.at[i, "_lat"], df.at[i, "_lon"]))
        return s, "supervisor mas cercano (ninguna zona cubre " + str(df.at[i, COL_DISTRITO]) + ")"

    def separar(et: str, sup: Auditor, paso: str, etiqueta: str) -> None:
        filas = [i for i in df.index if df.at[i, "_et"] and mismo_tecnico(df.at[i, "_et"], et) and libre(i)]
        filas.sort(key=lambda i: df.at[i, "_turno"])  # AM antes que PM
        if not filas:
            log(paso, "warn", f"{et}: no tiene ordenes disponibles en la agenda.")
            return
        et_de_sup[df.at[filas[0], "_et"]] = sup.nombre
        n_auto = n_res = 0
        for i in filas:
            if not alcanza(sup, i):
                log(paso, "bad", f"{et}: la orden {df.at[i, COL_OT]} es de {df.at[i, '_partner']} y "
                                 f"{sup.nombre} solo trabaja con {zonas.get(sup.nombre, {}).get('alcance')}.")
                continue
            t = df.at[i, "_turno"]
            if not tiene_turno(sup, t):
                lat, lon = referencia(sup, t)
                registrar(sup, i, haversine_km(lat, lon, df.at[i, "_lat"], df.at[i, "_lon"]), f"{paso} · {etiqueta}")
                n_auto += 1
            else:
                df.at[i, "Reservada para"] = sup.nombre
                n_res += 1
        if n_auto or n_res:
            log(paso, "ok", f"{et} separado para {sup.nombre}: {n_auto} tarea(s) automatica(s)"
                            + (f", {n_res} orden(es) reservada(s) para que la(s) anada a mano" if n_res else "") + ".")

    # ---------------- P1 · ET nuevos (standby) ----------------
    if STANDBY_ET_NUEVOS:
        log("P1", "warn", "ET nuevos en standby: no tienen prioridad. La asignacion empieza en ET criticos.")

    # ---------------- P2 · ET criticos ----------------
    for nota in notas_criticos or []:
        log("P2", "info", nota)
    log("P2", "info", f"{len(criticos)} ET critico(s) vigente(s) para el {fecha}.")
    for c in criticos:
        et = c["et"]
        if sup_del_et(et):
            log("P2", "info", f"{et} ya estaba separado para {sup_del_et(et)}.")
            continue
        filas = sorted([i for i in df.index if df.at[i, "_et"] and mismo_tecnico(df.at[i, "_et"], et) and libre(i)],
                       key=lambda i: df.at[i, "_turno"])
        if not filas:
            log("P2", "warn", f"{et} es critico pero no tiene ordenes disponibles en la agenda.")
            continue
        sup, via = responsable(filas[0])
        if sup is None:
            log("P2", "bad", f"{et} es critico pero ningun supervisor lo puede tomar (alcance de partner).")
            continue
        log("P2", "info", f"{et}: su 1.a orden es en {df.at[filas[0], COL_DISTRITO]} -> a cargo de {sup.nombre} ({via}).")
        separar(et, sup, "P2", "ET critico" + (f" ({c.get('motivo')})" if c.get("motivo") else ""))

    # ---------------- P3 · ET reservados ----------------
    log("P3", "info", f"{len(reservas)} ET reservado(s) para el {fecha}.")
    for r in reservas:
        et, nombre_sup = str(r["et"]).strip(), str(r["supervisor"]).strip()
        sup = sup_por_nombre.get(nombre_sup)
        if sup is None:
            log("P3", "bad", f"{et}: el supervisor '{nombre_sup}' no existe en config/supervisores.json (o no tiene coordenadas).")
            continue
        ya = sup_del_et(et)
        if ya:
            log("P3", "info", f"{et} ya estaba separado para {ya} en un paso anterior.")
            continue
        separar(et, sup, "P3", f"ET reservado por {sup.nombre}")

    # ---------------- P4 · Zona / cercania ----------------
    for t in ("AM", "PM"):
        for sup in supervisores:
            if tiene_turno(sup, t):
                continue
            lat, lon = referencia(sup, t)
            pool = [i for i in df.index if libre(i) and df.at[i, "_turno"] == t and alcanza(sup, i)
                    and (sup_del_et(df.at[i, "_et"]) in (None, sup.nombre))]
            con_zona = bool(zonas.get(sup.nombre, {}).get("distritos"))
            pool_zona = [i for i in pool if en_zona(sup, i)] if con_zona else []
            punto = "su tarea AM" if (t == "PM" and (lat, lon) != (sup.lat, sup.lon)) else "su base"
            elegido_pool, motivo = (pool_zona, "P4 · En su zona") if pool_zona else (pool, f"P4 · Mas cercana a {punto}")
            if con_zona and not pool_zona and pool:
                motivo = "P4 · Sin ordenes en su zona: la mas cercana"
            if not elegido_pool:
                log("P4", "warn", f"{sup.nombre} ({t}): no hay ordenes libres para el supervisor.")
                avisos.append({"auditor": sup.nombre, "turno": t,
                               "mensaje": f"No había actividades {t} disponibles para el supervisor."})
                continue
            i = min(elegido_pool, key=lambda k: haversine_km(lat, lon, df.at[k, "_lat"], df.at[k, "_lon"]))
            d = haversine_km(lat, lon, df.at[i, "_lat"], df.at[i, "_lon"])
            registrar(sup, i, d, f"{motivo}, a {d:.1f} km")
            if df.at[i, "_partner"]:
                et_de_sup.setdefault(df.at[i, "_et"], sup.nombre)
            log("P4", "ok", f"{sup.nombre} ({t}): OT {df.at[i, COL_OT]} en {df.at[i, COL_DISTRITO]}, a {d:.1f} km. {motivo.split(' · ')[1]}.")

    # ---------------- Inspectores (reglas de siempre) ----------------
    def elegir_mas_cercana(pool_idx: list[int], lat: float, lon: float) -> tuple[int | None, float | None]:
        mejor_idx, mejor_dist = None, None
        for idx in pool_idx:
            d = haversine_km(lat, lon, df.at[idx, "_lat"], df.at[idx, "_lon"])
            if mejor_dist is None or d < mejor_dist:
                mejor_idx, mejor_dist = idx, d
        return mejor_idx, mejor_dist

    def elegir(pool_idx: list[int], lat: float, lon: float) -> tuple[int | None, float | None]:
        # 1) top 5 del mes anterior al final, 2) ET sin auditorias este mes,
        # 3) menos auditorias, 4) a igual conteo, el mas cercano.
        if not pool_idx:
            return None, None
        otros = [i for i in pool_idx if not df.at[i, "_top_prev"]]
        if otros:
            pool_idx = otros
        sin_aud = [i for i in pool_idx if df.at[i, "_n_aud"] == 0]
        if sin_aud:
            pool_idx = sin_aud
        menor = min(df.at[i, "_n_aud"] for i in pool_idx)
        return elegir_mas_cercana([i for i in pool_idx if df.at[i, "_n_aud"] == menor], lat, lon)

    def pool_inspector(t: str) -> list[int]:
        # Nunca ordenes de un ET separado para un supervisor.
        return [i for i in df.index if libre(i) and df.at[i, "_turno"] == t and sup_del_et(df.at[i, "_et"]) is None]

    for auditor in auditores:
        for t in ("AM", "PM"):
            lat, lon = referencia(auditor, t)
            idx, dist = elegir(pool_inspector(t), lat, lon)
            if idx is None:
                avisos.append({"auditor": auditor.nombre, "turno": t,
                               "mensaje": f"No había actividades {t} disponibles para asignar."})
                log("Inspectores", "warn", f"{auditor.nombre} ({t}): no quedan ordenes disponibles.")
                continue
            registrar(auditor, idx, dist, "Inspector · prioridad ET y cercania")
            log("Inspectores", "ok", f"{auditor.nombre} ({t}): OT {df.at[idx, COL_OT]} en {df.at[idx, COL_DISTRITO]}, a {dist:.1f} km.")

    # --- Backup (2.a prioridad) de cada actividad de INSPECTOR (Valeria, 20/10/2026) ---
    # Igual que antes; ademas nunca propone una orden de un ET separado para un supervisor.
    df["Backup OT"] = ""
    df["Backup motivo"] = ""
    usados_bk: set[int] = set()
    ets_bk: list[str] = []
    for auditor in auditores:
        for asign in auditor.asignaciones:
            p_idx = asign.get("_idx")
            if p_idx is None:
                continue
            turno_p = df.at[p_idx, "_turno"]
            et_p = str(df.at[p_idx, "_et"])
            candidatos = []
            for i in pool_inspector(turno_p):
                if i in usados_bk:
                    continue
                et_i = str(df.at[i, "_et"])
                if et_i.strip() and (any(mismo_tecnico(et_i, e) for e in ets_bk)
                                     or (et_p.strip() and mismo_tecnico(et_i, et_p))):
                    continue
                candidatos.append(i)
            b_idx, b_dist = elegir(candidatos, df.at[p_idx, "_lat"], df.at[p_idx, "_lon"])
            if b_idx is None:
                continue
            usados_bk.add(b_idx)
            if str(df.at[b_idx, "_et"]).strip():
                ets_bk.append(str(df.at[b_idx, "_et"]))
            n_aud = int(df.at[b_idx, "_n_aud"])
            if df.at[b_idx, "_top_prev"]:
                motivo = "ET del Top 5 del mes anterior (última opción, no había otro ET en el turno)"
            elif n_aud == 0:
                motivo = "ET sin auditorías este mes"
            else:
                motivo = f"{n_aud} auditoría{'' if n_aud == 1 else 's'} este mes"
            if b_dist is not None:
                motivo += f" · a {b_dist:.1f} km"
            df.at[p_idx, "Backup OT"] = str(df.at[b_idx, COL_OT])
            df.at[p_idx, "Backup motivo"] = motivo

    libres_fin = sum(1 for i in df.index if libre(i))
    reservadas = int((df["Reservada para"] != "").sum())
    log("Fin", "info", f"Listo. Quedan {libres_fin} orden(es) libre(s)"
                       + (f" y {reservadas} reservada(s) para supervisores" if reservadas else "") + ".")
    return df, avisos, bitacora


def construir_resumen(auditores: list[Auditor]) -> pd.DataFrame:
    filas = []
    for a in auditores:
        if not a.asignaciones:
            filas.append({"Auditor": a.nombre, "Turno": "-", "OT": "-", "Cliente": "-",
                          "Distrito": "-", "Dirección": "-", "Distancia (km)": "-", "Grupo": "-", "Auditorías ET (mes)": "-"})
        for asign in a.asignaciones:
            filas.append({
                "Auditor": a.nombre,
                "Turno": asign["turno"],
                "OT": asign["orden_trabajo"],
                "Cliente": asign["cliente"],
                "Distrito": asign["distrito"],
                "Dirección": asign["direccion"],
                "Distancia (km)": asign["distancia_km"],
                "Grupo": asign.get("grupo", ""),
                "Auditorías ET (mes)": asign.get("aud_et", ""),
                "Motivo": asign.get("motivo", ""),
            })
    return pd.DataFrame(filas)


def main():
    ap = argparse.ArgumentParser(description="Asigna auditorías (AM/PM) priorizando ET con menos auditorías del mes y, a igual conteo, por cercanía.")
    ap.add_argument("--entrada", required=True, help="Excel formato 'reducido' (8 columnas)")
    ap.add_argument("--auditores", required=True, help="JSON con la lista de auditores y sus coordenadas")
    ap.add_argument("--salida", required=True, help="Ruta del Excel de salida")
    ap.add_argument(
        "--supervisores",
        default=str(Path(__file__).resolve().parent.parent / "config" / "supervisores.json"),
        help="config/supervisores.json -- supervisores con asignacion automatica por ubicacion (opcional).",
    )
    ap.add_argument(
        "--formulario-json",
        default=str(FORMULARIO_JSON_DEFAULT),
        help="data/output/formulario_auditoria.json -- de ahi sale el conteo de auditorias del mes por ET.",
    )
    ap.add_argument("--fecha", default=None,
                    help="Fecha de la agenda (AAAA-MM-DD). Por defecto: manana (hora Lima). Define que ET criticos estan vigentes y que reservas aplican.")
    ap.add_argument("--zonas", default=str(CONFIG_DIR / "zonas_supervisores.json"),
                    help="config/zonas_supervisores.json -- distritos y alcance de partner de cada supervisor.")
    ap.add_argument("--criticos", default=str(CONFIG_DIR / "et_criticos.json"),
                    help="config/et_criticos.json -- ET en seguimiento por calidad (prioridad 2).")
    ap.add_argument("--reservas", default=str(CONFIG_DIR / "et_reservados.json"),
                    help="config/et_reservados.json -- ET reservados por un supervisor para una fecha (prioridad 3).")
    args = ap.parse_args()

    fecha = args.fecha or (datetime.now(ZoneInfo("America/Lima")) + timedelta(days=1)).strftime("%Y-%m-%d")
    zonas = cargar_zonas(Path(args.zonas))
    criticos, notas_criticos = cargar_criticos(Path(args.criticos), fecha)
    reservas = cargar_reservas(Path(args.reservas), fecha)

    df = cargar_actividades(Path(args.entrada))
    auditores = cargar_auditores(Path(args.auditores))
    conteo_tecnicos = conteo_auditorias_por_tecnico_mes(Path(args.formulario_json))
    top_prev = top_auditados_mes_anterior(Path(args.formulario_json))
    supervisores = cargar_supervisores(Path(args.supervisores))
    df_resultado, avisos, bitacora = asignar(df, auditores, conteo_tecnicos, top_prev, supervisores,
                                             fecha=fecha, zonas=zonas, criticos=criticos, reservas=reservas,
                                             notas_criticos=notas_criticos)

    cols_salida = REQUIRED_COLS + [c for c in [COL_ESTADO, COL_ESPECIALISTA, COL_GRUPO, "Backup OT", "Backup motivo",
                                               "Motivo asignacion", "Reservada para"] if c in df_resultado.columns]
    df_final = df_resultado[cols_salida]
    df_resumen = construir_resumen(auditores + supervisores)

    salida = Path(args.salida)
    salida.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(salida, engine="openpyxl") as writer:
        df_final.to_excel(writer, sheet_name="Actividades", index=False)
        df_resumen.to_excel(writer, sheet_name="Resumen_Asignacion", index=False)
        pd.DataFrame(bitacora, columns=["paso", "tipo", "texto"]).to_excel(writer, sheet_name="Bitacora", index=False)

    total_asignadas = int((df_final[COL_AUDITOR].astype(str).str.strip() != "").sum())
    print(f"OK -> {salida}")
    print(f"Actividades asignadas: {total_asignadas} de {len(df_final)}")
    if conteo_tecnicos:
        top = sorted(conteo_tecnicos.items(), key=lambda kv: -kv[1])[:5]
        print("\nPrioridad por menos auditorias del mes (BETA y ALFA). Mas auditados: "
              + ", ".join(f"{n} ({c})" for n, c in top))
    else:
        print("\nSin conteo de auditorias del mes: se asigno solo por cercania.")
    if top_prev:
        print("Ultima prioridad (top 5 auditados del mes anterior): " + ", ".join(top_prev))
    else:
        print("Sin datos del mes anterior: no se aplica la ultima prioridad.")
    print(f"Supervisores con asignacion automatica: {len(supervisores)}" + (" (" + ", ".join(s.nombre for s in supervisores) + ")" if supervisores else ""))
    n_bk = int((df_final["Backup OT"].astype(str).str.strip() != "").sum()) if "Backup OT" in df_final.columns else 0
    print(f"Backups (2.a prioridad) definidos: {n_bk} de {total_asignadas} actividades asignadas.")
    print(f"\nBitacora de supervisores (agenda del {fecha}):")
    for b in bitacora:
        print(f"  [{b['paso']}] {b['texto']}")
    if avisos:
        print("\nAvisos:")
        for av in avisos:
            print(f"  - {av['auditor']} ({av['turno']}): {av['mensaje']}")

    if not sys.stdout.isatty():
        return
    print("\nResumen por auditor:")
    print(df_resumen.to_string(index=False))


if __name__ == "__main__":
    main()
