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

  - 02/11/2026: cada INSPECTOR pasa a tener 2 actividades AM obligatorias
    (las 2 reales desde que corre el motor, ya no 1 real + 1 "backup" que
    había que aceptar a mano) y sigue con 1 PM. La 2.a AM se elige con el
    mismo criterio de prioridad por ET de arriba, pero de la actividad MAS
    CERCANA A LA 1.a AM del inspector (igual que ya hacía el PM, que se
    ubica cerca de la AM). Los supervisores NO cambian: siguen con 1 por
    turno. (Lo de que la 2.a AM/la PM del inspector "pueda repetirse" con
    la actividad de un supervisor -- o sea, que el mismo número de orden
    quede también asignado a un supervisor, con una etiqueta que lo marque
    -- Valeria lo pidió el mismo día pero el código que protege sus cambios
    manuales día a día (proteger_asignacion.py) y el servidor (server/app.py)
    hoy asumen que cada orden tiene UN solo auditor, así que duplicar una
    orden entre 2 personas había que hacerlo con cuidado ahí también.
    Valeria, 02/11/2026 más tarde: "obviemos eso por ahora" -- queda
    descartado por el momento. Además pasa a ser solo 1 backup EXTRA por
    inspector en total (no 1 por cada una de sus 3 actividades), elegido
    solo entre actividades SIN auditor -- ver más abajo.)

  - 03/11/2026 (Valeria): REGLAS DE FRECUENCIA por ET -- (1) 1 vez por DIA:
    nunca se asignan 2 actividades del mismo ET el mismo dia (regla dura, vale
    para inspectores y sus backups); (2) 1 vez por SEMANA (lunes a
    domingo, hora de Lima): un ET ya auditado en la semana de la agenda pasa a
    ultima opcion; (3) 4 veces MAXIMO por mes: un ET con 4+ auditorias en el mes
    de la agenda tambien pasa a ultima opcion. (2) y (3) son "suaves": si en el
    turno no queda otro ET disponible igual se asigna (y sale un aviso) para no
    dejar a un inspector sin actividad. El orden queda: (a) ET que cumple
    semana y mes, (b) no top 5 del mes anterior, (c) sin auditorias este mes /
    menos auditorias, (d) mas cercano. La semana y el mes se calculan con la
    fecha de la agenda (--fecha), no con la de hoy.
  - 03/11/2026 (Valeria): estas reglas de frecuencia son UNICAMENTE para
    inspectores; los supervisores no las tienen.
  - 03/11/2026 (Valeria, mas tarde): la regla de 1 por SEMANA ya no cambia la asignacion; solo
    se muestra como etiqueta de alerta en el dashboard. Siguen: 1 por dia (dura) y 4 al mes.
  - 03/11/2026 (Valeria): ZONAS por inspector (dashboard/data/zonas.json, se
    editan desde Criterios; si el archivo no existe se usan las de ZONAS_DEFAULT).
    Cada inspector tiene 4 distritos prioritarios y aplican a sus 3 actividades
    (2 AM + 1 PM). Las zonas van DESPUES de las reglas de ET: el motor primero
    define el nivel de prioridad por ET (frecuencia semana/mes, top 5, menos
    auditorias) y, dentro de ese nivel, prefiere la pareja (actividad, inspector)
    cuyo distrito esta en las zonas del inspector (la mas cercana entre ellas).
    Si ninguna calza, toma la mas cercana a su ubicacion y sale un aviso "fuera
    de zona" para que se vea. Los supervisores no usan zonas.
  - 03/11/2026 (Valeria): los ETs nuevos quedan reservados 1 SEMANA desde el dia
    en que se agregan (ETS_NUEVOS_DIAS) y despues se liberan solos; tambien se
    pueden quitar antes desde Criterios.
  - 03/11/2026 (Valeria): distritos y nombres de ET se normalizan
    (scripts/normalizar_nombres.py).
  - 03/11/2026 (Valeria): lista de ETs NUEVOS (dashboard/data/ets_nuevos.json,
    se edita desde Criterios): un ET nuevo no se asigna a inspectores ni como
    backup; los supervisores si pueden tomarlo.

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
import json
import math
import sys
import unicodedata
from dataclasses import dataclass, field
from datetime import datetime, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent))
from normalizar_nombres import canon_distrito  # noqa: E402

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
ETS_NUEVOS_DEFAULT = Path(__file__).resolve().parent.parent / "dashboard" / "data" / "ets_nuevos.json"
ZONAS_JSON_DEFAULT = Path(__file__).resolve().parent.parent / "dashboard" / "data" / "zonas.json"
CRITERIOS_SUP_DEFAULT = Path(__file__).resolve().parent.parent / "dashboard" / "data" / "criterios_supervision.json"
ZONAS_DEFAULT = {
  "Mateo Rojas": ["La Perla", "Breña", "San Miguel", "Pueblo Libre"],
  "Diego Campos": ["Miraflores", "San Borja", "Lince", "San Isidro"],
  "Lucas Paredes": ["San Miguel", "Magdalena", "Jesús María", "Pueblo Libre"],
  "Bruno Salas": ["Santiago de Surco", "Barranco", "Miraflores", "Surquillo"]
}
MAX_AUDITORIAS_MES = 4      # Valeria, 03/11/2026: maximo 4 auditorias por ET al mes
MAX_AUDITORIAS_SEMANA = 1   # ... y 1 por semana (y 1 por dia: regla dura en asignar())
MAX_DESEMPENO_SEMANA = 3
MAX_DESEMPENO_MEDIO_SEMANA = 2
MAX_DESEMPENO_MES = 8
GENERAR_BACKUPS = False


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


def norm_distrito(s) -> str:
    """Clave de comparacion de un distrito: usa el nombre canonico (normalizar_nombres.py) sin tildes
    ni mayusculas, asi 'Jesus Maria', 'Jesús María', 'Callao - La Perla' y 'La Perla' coinciden."""
    return _sin_tildes(canon_distrito(s)).upper()


def cargar_zonas(path: Path) -> dict[str, list[str]]:
    """{inspector: [distritos]} de dashboard/data/zonas.json ({"zonas": {...}});
    si no existe o esta mal formado, las ZONAS_DEFAULT."""
    try:
        datos = json.loads(Path(path).read_text(encoding="utf-8"))
        z = datos.get("zonas")
        if isinstance(z, dict):
            return {str(k): [str(d) for d in v] for k, v in z.items() if isinstance(v, list)}
    except Exception:
        pass
    return {k: list(v) for k, v in ZONAS_DEFAULT.items()}


def cargar_restricciones_distrito(path: Path) -> dict[str, list[str]]:
    """Bloqueos duros por inspector guardados junto a las zonas."""
    try:
        datos = json.loads(Path(path).read_text(encoding="utf-8"))
        r = datos.get("restricciones")
        if isinstance(r, dict):
            return {str(k): [str(d) for d in v] for k, v in r.items() if isinstance(v, list)}
    except Exception:
        pass
    return {}


def zonas_del_auditor(nombre: str, zonas: dict[str, list[str]]) -> set[str]:
    """Distritos (normalizados) del inspector. Empareja por nombre normalizado o, si
    cambia la grafia del nombre (Jhon/John), por mismo apellido y mismas letras en el nombre."""
    n = _sin_tildes(nombre).upper().split()
    for k, v in zonas.items():
        kk = _sin_tildes(k).upper().split()
        if kk == n or (kk and n and kk[-1] == n[-1] and sorted(kk[0]) == sorted(n[0])):
            return {norm_distrito(d) for d in v}
    return set()


def _hoy_lima():
    return datetime.now(ZoneInfo("America/Lima")).date()


ETS_NUEVOS_DIAS = 7   # un ET nuevo queda reservado 1 semana desde que se agrega (Valeria, 03/11/2026)


def cargar_ets_nuevos(path: Path, fecha=None) -> list[str]:
    """Nombres VIGENTES de dashboard/data/ets_nuevos.json ({"ets":[{"nombre","agregado"}]}).
    Si trae desde/hasta, solo queda priorizado dentro de ese rango inclusivo. Los
    registros antiguos sin rango conservan la regla de 7 dias desde 'agregado'.
    Devuelve [] si el archivo no existe o esta mal formado."""
    fecha = fecha or _hoy_lima()
    try:
        datos = json.loads(Path(path).read_text(encoding="utf-8"))
    except Exception:
        return []
    out = []
    for e in datos.get("ets", []):
        nombre = str(e.get("nombre", "")).strip()
        if not nombre:
            continue
        try:
            desde_txt = str(e.get("desde", ""))[:10]
            hasta_txt = str(e.get("hasta", ""))[:10]
            if desde_txt and hasta_txt:
                desde = datetime.strptime(desde_txt, "%Y-%m-%d").date()
                hasta = datetime.strptime(hasta_txt, "%Y-%m-%d").date()
                if fecha < desde or fecha > hasta:
                    continue
                out.append(nombre)
                continue
            agregado = datetime.strptime(str(e.get("agregado", ""))[:10], "%Y-%m-%d").date()
            if fecha >= agregado + timedelta(days=ETS_NUEVOS_DIAS):
                continue
        except ValueError:
            pass   # sin fecha valida: queda reservado hasta que lo quiten a mano
        out.append(nombre)
    return out


def es_et_nuevo(especialista: str, ets_nuevos: list[str]) -> bool:
    if not str(especialista or "").strip():
        return False
    return any(mismo_tecnico(str(especialista), n) for n in ets_nuevos)


def cargar_criterios_supervision(path: Path) -> dict:
    try:
        datos = json.loads(Path(path).read_text(encoding="utf-8"))
        return datos if isinstance(datos, dict) else {}
    except Exception:
        return {}


def datos_supervision(formulario: Path, fecha, criterios: dict, ets_path: Path) -> tuple[set[str], set[str], dict[str, str]]:
    """Devuelve críticos de la semana anterior, ET de TMO alto y partner conocido por ET."""
    try:
        auditorias = json.loads(formulario.read_text(encoding="utf-8")).get("auditorias", [])
    except Exception:
        auditorias = []
    inicio_actual = fecha - timedelta(days=fecha.weekday())
    inicio_anterior, fin_anterior = inicio_actual - timedelta(days=7), inicio_actual - timedelta(days=1)
    criticos, partners = set(), {}
    for a in auditorias:
        et = str(a.get("recurso") or "").strip()
        partner = str(a.get("partner") or "").strip().upper()
        if et and partner in ("BETA", "ALFA"):
            partners[et] = partner
        try:
            fa = datetime.strptime(str(a.get("fecha_iso") or "")[:10], "%Y-%m-%d").date()
        except ValueError:
            continue
        if et and inicio_anterior <= fa <= fin_anterior and int(a.get("criticos") or 0) > 0:
            criticos.add(et)
    for e in criterios.get("criticos_manuales", []):
        et, partner = str(e.get("nombre") or "").strip(), str(e.get("partner") or "").strip().upper()
        if et:
            criticos.add(et)
            if partner in ("BETA", "ALFA"): partners[et] = partner
    for e in criterios.get("desempeno_bajo", []):
        et, partner = str(e.get("nombre") or "").strip(), str(e.get("partner") or "").strip().upper()
        if et and partner in ("BETA", "ALFA"):
            partners[et] = partner
    tmo = set()
    for e in criterios.get("tmo_alto", []):
        et, partner = str(e.get("nombre") or "").strip(), str(e.get("partner") or "").strip().upper()
        if et:
            tmo.add(et)
            if partner in ("BETA", "ALFA"): partners[et] = partner
    try:
        for e in json.loads(ets_path.read_text(encoding="utf-8")).get("ets", []):
            et, partner = str(e.get("nombre") or "").strip(), str(e.get("partner") or "").strip().upper()
            if et and partner in ("BETA", "ALFA"): partners[et] = partner
    except Exception:
        pass
    return criticos, tmo, partners


def desempeno_auditoria_dos_meses(formulario: Path, fecha) -> tuple[set[str], set[str]]:
    """ET bajo 90% y ET de 90% a menos de 95%, consolidando mes actual y anterior."""
    try:
        auditorias = json.loads(formulario.read_text(encoding="utf-8")).get("auditorias", [])
    except Exception:
        auditorias = []
    mes_actual = fecha.strftime("%Y-%m")
    mes_anterior = (fecha.replace(day=1) - timedelta(days=1)).strftime("%Y-%m")
    por_et: dict[str, dict] = {}
    for a in auditorias:
        et, mes = str(a.get("recurso") or "").strip(), str(a.get("fecha_iso") or "")[:7]
        if not et or mes not in (mes_anterior, mes_actual):
            continue
        v = por_et.setdefault(et, {"n": 0, "sum": 0.0, "rc": 0, "rn": 0, "con_respuestas": 0})
        v["n"] += 1
        v["sum"] += float(a.get("cumplimiento_pct") or 0)
        if "respuestas_cumple" in a and "respuestas_no_cumple" in a:
            v["rc"] += int(a.get("respuestas_cumple") or 0)
            v["rn"] += int(a.get("respuestas_no_cumple") or 0)
            v["con_respuestas"] += 1
    bajos, medios = set(), set()
    for et, v in por_et.items():
        total_respuestas = v["rc"] + v["rn"]
        pct = (v["rc"] / total_respuestas * 100) if v["con_respuestas"] and total_respuestas else (v["sum"] / v["n"])
        if pct < 90:
            bajos.add(et)
        elif pct < 95:
            medios.add(et)
    return bajos, medios


def valor_por_et(especialista: str, valores) -> bool:
    return any(mismo_tecnico(str(especialista or ""), str(v)) for v in valores)


def partner_del_et(especialista: str, partners: dict[str, str]) -> str:
    raw = str(especialista or "").strip()
    up = raw.upper()
    if up.startswith("BETA_"): return "BETA"
    if up.startswith("ALFA_"): return "ALFA"
    for et, partner in partners.items():
        if mismo_tecnico(raw, et): return partner
    return ""


def conteo_auditorias_por_tecnico_semana(ruta_formulario_json: Path, fecha=None) -> dict[str, int]:
    """{tecnico: auditorias (ID WO distintos) en la semana lunes-domingo de
    `fecha` (hora de Lima; por defecto hoy)}. {} si no hay archivo."""
    if not ruta_formulario_json.exists():
        return {}
    fecha = fecha or _hoy_lima()
    lunes = fecha - timedelta(days=fecha.weekday())
    domingo = lunes + timedelta(days=6)
    datos = json.loads(ruta_formulario_json.read_text(encoding="utf-8"))
    vistos: dict[str, set[str]] = {}
    for a in datos.get("auditorias", []):
        recurso = a.get("recurso")
        f = str(a.get("fecha_iso") or "")[:10]
        if not recurso or len(f) != 10:
            continue
        if not (lunes.isoformat() <= f <= domingo.isoformat()):
            continue
        vistos.setdefault(recurso, set()).add(clave_auditoria(a))
    return {r: len(c) for r, c in vistos.items()}


def conteo_auditorias_por_tecnico_mes(ruta_formulario_json: Path, fecha=None) -> dict[str, int]:
    """Lee data/output/formulario_auditoria.json (lo arma
    build_dashboard_data.py y lo sube a este mismo repo) y devuelve
    {tecnico: auditorias del mes en curso (hora de Lima)}, contando ID WO
    distintos por tecnico, de BETA y ALFA. {} si el archivo todavia no
    existe -- entonces nadie tiene prioridad y se asigna solo por cercania."""
    if not ruta_formulario_json.exists():
        return {}
    datos = json.loads(ruta_formulario_json.read_text(encoding="utf-8"))
    mes_actual = (fecha or _hoy_lima()).strftime("%Y-%m")
    vistos: dict[str, set[str]] = {}
    for a in datos.get("auditorias", []):
        recurso = a.get("recurso")
        if not recurso:
            continue
        if not str(a.get("fecha_iso") or "").startswith(mes_actual):
            continue
        vistos.setdefault(recurso, set()).add(clave_auditoria(a))
    return {r: len(claves) for r, claves in vistos.items()}


def top_auditados_mes_anterior(ruta_formulario_json: Path, n: int = 5, fecha=None) -> list[str]:
    """Los n ET con mas auditorias (ID WO distintos) en el MES ANTERIOR (hora de
    Lima), de BETA y ALFA. [] si el archivo no existe o no hay datos de ese mes.
    Empate en el ultimo lugar: se desempata por nombre."""
    if not ruta_formulario_json.exists():
        return []
    datos = json.loads(ruta_formulario_json.read_text(encoding="utf-8"))
    hoy = fecha or _hoy_lima()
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
    lat: float = 0.0
    lon: float = 0.0
    asignaciones: list[dict] = field(default_factory=list)


def cargar_auditores(path: Path) -> list[Auditor]:
    data = json.loads(path.read_text(encoding="utf-8"))
    auditores = [Auditor(nombre=a["nombre"], lat=float(a["lat"]), lon=float(a["lon"]))
                 for a in data["auditores"]]
    if not auditores:
        raise ValueError("El archivo de auditores no tiene ningún auditor.")
    return auditores


def cargar_supervisores(path: Path) -> list[Auditor]:
    """Carga supervisores. Su asignación se basa en partner y zonas; no requiere coordenadas."""
    if not path.exists():
        return []
    data = json.loads(path.read_text(encoding="utf-8"))
    sups = []
    for s in data.get("supervisores", []):
        try:
            sups.append(Auditor(nombre=s["name"]))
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
        c = parse_coordenadas(row[COL_COORD])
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


def asignar(
    df: pd.DataFrame, auditores: list[Auditor], conteo_tecnicos: dict[str, int] | None = None,
    top_prev: list[str] | None = None, supervisores: list[Auditor] | None = None,
    conteo_semana: dict[str, int] | None = None, ets_nuevos: list[str] | None = None,
    zonas: dict[str, list[str]] | None = None, criterios_supervision: dict | None = None,
    criticos_supervision: set[str] | None = None, tmo_supervision: set[str] | None = None,
    partners_et: dict[str, str] | None = None, restricciones_distrito: dict[str, list[str]] | None = None,
    fecha_asignacion=None, desempeno_aud_bajo: set[str] | None = None,
    desempeno_aud_medio: set[str] | None = None,
) -> tuple[pd.DataFrame, list[dict]]:
    df = df.copy()
    conteo_tecnicos = conteo_tecnicos or {}
    conteo_semana = conteo_semana or {}
    ets_nuevos = ets_nuevos or []
    top_prev = top_prev or []
    criterios_supervision = criterios_supervision or {}
    criticos_supervision = criticos_supervision or set()
    tmo_supervision = tmo_supervision or set()
    partners_et = partners_et or {}
    restricciones_distrito = restricciones_distrito or {}
    desempeno_aud_bajo = desempeno_aud_bajo or set()
    desempeno_aud_medio = desempeno_aud_medio or set()
    fecha_asignacion = fecha_asignacion or _hoy_lima()
    fecha_iso = fecha_asignacion.isoformat()
    desempeno_bajo = {
        str(e.get("nombre") or "").strip()
        for e in criterios_supervision.get("desempeno_bajo", [])
        if str(e.get("nombre") or "").strip()
        and str(e.get("desde") or "")[:10] <= fecha_iso <= str(e.get("hasta") or "")[:10]
    }
    # Se conserva en la salida para que exportar_json_dashboard.py y el
    # dashboard puedan mostrar por qué una orden fue priorizada.
    df["Criterio supervisión"] = ""

    if COL_ESPECIALISTA in df.columns:
        df["_desempeno_bajo"] = df[COL_ESPECIALISTA].apply(lambda esp: valor_por_et(esp, desempeno_bajo))
        df["_desempeno_aud_bajo"] = df[COL_ESPECIALISTA].apply(lambda esp: valor_por_et(esp, desempeno_aud_bajo))
        df["_desempeno_aud_medio"] = df[COL_ESPECIALISTA].apply(lambda esp: valor_por_et(esp, desempeno_aud_medio))
        df["_et_nuevo"] = df[COL_ESPECIALISTA].apply(lambda esp: es_et_nuevo(esp, ets_nuevos))
        df["_crit_sup"] = df[COL_ESPECIALISTA].apply(lambda esp: valor_por_et(esp, criticos_supervision))
        df["_tmo_sup"] = df[COL_ESPECIALISTA].apply(lambda esp: valor_por_et(esp, tmo_supervision))
        df["_partner_sup"] = df[COL_ESPECIALISTA].apply(lambda esp: partner_del_et(esp, partners_et))
        df["_n_sem"] = df[COL_ESPECIALISTA].apply(lambda esp: auditorias_del_tecnico(esp, conteo_semana))
    else:
        df["_desempeno_bajo"] = False
        df["_desempeno_aud_bajo"] = False
        df["_desempeno_aud_medio"] = False
        df["_et_nuevo"] = False
        df["_crit_sup"] = False
        df["_tmo_sup"] = False
        df["_partner_sup"] = ""
        df["_n_sem"] = 0
    df["_tope_sem_desempeno"] = MAX_DESEMPENO_MEDIO_SEMANA
    df.loc[df["_desempeno_bajo"] | df["_desempeno_aud_bajo"], "_tope_sem_desempeno"] = MAX_DESEMPENO_SEMANA
    # Regla 1 vez por DIA (Valeria, 03/11/2026): cuando un ET ya tiene una
    # actividad asignada ese dia, el resto de sus actividades dejan de estar
    # disponibles (para todos: inspectores, supervisores y backups).
    df["_bloq_dia"] = False
    df["_dist_norm"] = df[COL_DISTRITO].apply(norm_distrito)
    zonas = zonas if zonas is not None else {k: list(v) for k, v in ZONAS_DEFAULT.items()}
    zset = {au.nombre: zonas_del_auditor(au.nombre, zonas) for au in auditores}
    rset = {au.nombre: zonas_del_auditor(au.nombre, restricciones_distrito) for au in auditores}

    if COL_ESPECIALISTA in df.columns:
        df["_top_prev"] = df[COL_ESPECIALISTA].apply(lambda esp: es_top_mes_anterior(esp, top_prev))
    else:
        df["_top_prev"] = False

    if COL_ESPECIALISTA in df.columns:
        df["_n_aud"] = df[COL_ESPECIALISTA].apply(lambda esp: auditorias_del_tecnico(esp, conteo_tecnicos))
    else:
        df["_n_aud"] = 0

    disponibles_mask = (
        (~df["_ya_asignado"]) & (~df["_cancelada"]) & df["_lat"].notna() & df["_turno"].notna()
    )

    def _bloquear_et_dia(idx: int) -> None:
        if COL_ESPECIALISTA not in df.columns:
            return
        et = str(df.at[idx, COL_ESPECIALISTA])
        if not et.strip():
            return
        for j in df.index:
            if not df.at[j, "_bloq_dia"] and mismo_tecnico(et, str(df.at[j, COL_ESPECIALISTA])):
                df.at[j, "_bloq_dia"] = True

    # Actividades que ya venian con auditor (cambios manuales): su ET cuenta como usado hoy.
    # (solo si lo tiene un inspector: las reglas de frecuencia son unicamente para inspectores)
    _nombres_sup = {s.nombre for s in (supervisores or [])}
    for _i in df.index[df["_ya_asignado"] & (~df[COL_AUDITOR].isin(_nombres_sup))]:
        _bloquear_et_dia(_i)

    def _libres_regla(pool_idx: list[int]) -> list[int]:
        """Topes estrictos: global/bajo 3 por semana, medio 2; todos 8 al mes.
        Los ET regulares conservan el umbral mensual de 4 como última opción."""
        pool_idx = [i for i in pool_idx if
                    (int(df.at[i, "_n_aud"]) < MAX_DESEMPENO_MES
                     and int(df.at[i, "_n_sem"]) < int(df.at[i, "_tope_sem_desempeno"]))
                    or not (df.at[i, "_desempeno_bajo"] or df.at[i, "_desempeno_aud_bajo"] or df.at[i, "_desempeno_aud_medio"])]
        ok = [i for i in pool_idx if bool(df.at[i, "_desempeno_bajo"]) or bool(df.at[i, "_desempeno_aud_bajo"]) or bool(df.at[i, "_desempeno_aud_medio"]) or int(df.at[i, "_n_aud"]) < MAX_AUDITORIAS_MES]
        return ok if ok else pool_idx

    avisos: list[dict] = []
    hay_grupo = COL_GRUPO in df.columns

    def elegir_mas_cercana(pool_idx: list[int], lat: float, lon: float) -> tuple[int | None, float | None]:
        mejor_idx, mejor_dist = None, None
        for idx in pool_idx:
            d = haversine_km(lat, lon, df.at[idx, "_lat"], df.at[idx, "_lon"])
            if mejor_dist is None or d < mejor_dist:
                mejor_idx, mejor_dist = idx, d
        return mejor_idx, mejor_dist

    def elegir(pool_idx: list[int], lat: float, lon: float) -> tuple[int | None, float | None]:
        # 1) Primero se evalua el top 5 del mes anterior: esos ET van de ULTIMA
        #    opcion (solo si no queda nadie mas en el turno). 2) Entre los demas,
        #    primero los ET que aun NO tienen auditorias este mes. 3) Luego los de
        #    menos auditorias del mes en curso. 4) A igual conteo, el mas cercano.
        if not pool_idx:
            return None, None
        pool_idx = _libres_regla(pool_idx)
        if not pool_idx:
            return None, None
        prioridad_global = [i for i in pool_idx if df.at[i, "_desempeno_bajo"]]
        if prioridad_global:
            return elegir_mas_cercana(prioridad_global, lat, lon)
        prioridad_baja = [i for i in pool_idx if df.at[i, "_desempeno_aud_bajo"]]
        if prioridad_baja:
            return elegir_mas_cercana(prioridad_baja, lat, lon)
        prioridad_media = [i for i in pool_idx if df.at[i, "_desempeno_aud_medio"]]
        if prioridad_media:
            return elegir_mas_cercana(prioridad_media, lat, lon)
        otros = [i for i in pool_idx if not df.at[i, "_top_prev"]]
        if otros:
            pool_idx = otros
        sin_aud = [i for i in pool_idx if df.at[i, "_n_aud"] == 0]
        if sin_aud:
            pool_idx = sin_aud
        menor = min(df.at[i, "_n_aud"] for i in pool_idx)
        return elegir_mas_cercana([i for i in pool_idx if df.at[i, "_n_aud"] == menor], lat, lon)

    # --- Turnos AM y PM de los inspectores (Valeria, 28/10/2026): el orden de
    # prioridad por ET sigue siendo el mismo (top 5 del mes anterior al final,
    # luego ET sin auditorias este mes, luego menos auditorias) -- pero ahora,
    # DENTRO del grupo de actividades que quedan en ese mismo nivel de
    # prioridad, se busca la pareja (actividad, inspector) mas cercana entre
    # TODOS los inspectores que todavia no tienen actividad de ese turno, no
    # solo la mas cercana para el inspector al que le toca el turno segun el
    # orden de config/auditores.json. Asi una actividad en Surco no se le
    # "roba" a quien vive en Los Olivos solo por venir antes en la lista: se
    # asigna siempre al inspector mas cercano a cada actividad, respetando
    # primero los criterios de ET.
    def _tier_prioridad(pool_idx: list[int]) -> list[int]:
        if not pool_idx:
            return []
        pool_idx = _libres_regla(pool_idx)
        if not pool_idx:
            return []
        prioridad_global = [i for i in pool_idx if df.at[i, "_desempeno_bajo"]]
        if prioridad_global:
            return prioridad_global
        prioridad_baja = [i for i in pool_idx if df.at[i, "_desempeno_aud_bajo"]]
        if prioridad_baja:
            return prioridad_baja
        prioridad_media = [i for i in pool_idx if df.at[i, "_desempeno_aud_medio"]]
        if prioridad_media:
            return prioridad_media
        otros = [i for i in pool_idx if not df.at[i, "_top_prev"]]
        if otros:
            pool_idx = otros
        sin_aud = [i for i in pool_idx if df.at[i, "_n_aud"] == 0]
        if sin_aud:
            pool_idx = sin_aud
        menor = min(df.at[i, "_n_aud"] for i in pool_idx)
        return [i for i in pool_idx if df.at[i, "_n_aud"] == menor]

    def _asignar_turno(t: str, pendientes: list["Auditor"], refs: dict[str, tuple[float, float]]) -> dict[str, tuple[int, float]]:
        """Reparte las actividades disponibles del turno `t` entre los
        auditores de `pendientes`. En cada paso: se calcula el nivel de
        prioridad por ET vigente en lo que queda del pool y, dentro de ese
        nivel, se asigna la pareja (actividad, auditor) con menor distancia
        entre todas las combinaciones posibles. Se repite hasta que no queden
        actividades o no queden auditores pendientes."""
        resultado: dict[str, tuple[int, float]] = {}
        pool = df.index[disponibles_mask & (df["_turno"] == t) & (df[COL_AUDITOR] == "")
                        & (~df["_bloq_dia"])].tolist()
        restantes = list(pendientes)
        while pool and restantes:
            pool = [i for i in pool if not df.at[i, "_bloq_dia"]]
            if not pool:
                break
            tier = _tier_prioridad(pool)
            mejor = None   # (idx, auditor, dist, fuera_de_zona)
            for i in tier:
                for a in restantes:
                    if df.at[i, "_dist_norm"] in rset.get(a.nombre, ()):
                        continue
                    lat, lon = refs[a.nombre]
                    d = haversine_km(lat, lon, df.at[i, "_lat"], df.at[i, "_lon"])
                    fuera = df.at[i, "_dist_norm"] not in zset.get(a.nombre, ())
                    # Dentro del nivel de ET: primero las parejas en zona del inspector, luego la distancia.
                    # (Un inspector sin zonas definidas queda siempre "fuera": solo cuenta la distancia.)
                    if mejor is None or (fuera, d) < (mejor[3], mejor[2]):
                        mejor = (i, a, d, fuera)
            if mejor is None:
                break
            idx, auditor_sel, dist, _fuera = mejor
            df.at[idx, COL_AUDITOR] = auditor_sel.nombre
            _bloquear_et_dia(idx)
            resultado[auditor_sel.nombre] = (idx, dist)
            pool.remove(idx)
            restantes.remove(auditor_sel)
        return resultado

    def _registrar(auditor: "Auditor", t: str, idx: int, dist: float, extra: bool = False) -> None:
        auditor.asignaciones.append({
            "turno": t,
            "orden_trabajo": df.at[idx, COL_OT],
            "cliente": df.at[idx, COL_NOMBRE],
            "distrito": df.at[idx, COL_DISTRITO],
            "direccion": df.at[idx, COL_DIRECCION],
            "distancia_km": round(dist, 2),
            "grupo": df.at[idx, COL_GRUPO] if hay_grupo else "",
            "aud_et": int(df.at[idx, "_n_aud"]),
            # "extra" (Valeria, 02/11/2026): True = es la 2.a AM obligatoria
            # del inspector (antes era la sugerencia de "backup").
            "extra": extra,
            "_idx": idx,
        })

    cfg_sup = criterios_supervision.get("supervisores", {})

    def _registrar_sup(sup: "Auditor", t: str, idx: int, prioridad: int, fuera: bool) -> None:
        etiqueta = "Desempeño global bajo" if prioridad == 0 else "Desempeño Auditoría bajo" if prioridad == 1 else "Desempeño Auditoría Medio" if prioridad == 2 else "ET nuevo" if prioridad == 3 else "ET crítico" if prioridad == 4 else "ET mayor TMO" if prioridad == 5 else ""
        df.at[idx, COL_AUDITOR] = sup.nombre
        df.at[idx, "Criterio supervisión"] = etiqueta
        sup.asignaciones.append({
            "turno": t, "orden_trabajo": df.at[idx, COL_OT], "cliente": df.at[idx, COL_NOMBRE],
            "distrito": df.at[idx, COL_DISTRITO], "direccion": df.at[idx, COL_DIRECCION],
            "distancia_km": "", "grupo": df.at[idx, COL_GRUPO] if hay_grupo else "",
            "aud_et": int(df.at[idx, "_n_aud"]), "criterio_supervision": etiqueta, "_idx": idx,
        })
        if fuera:
            avisos.append({"auditor": sup.nombre, "turno": t,
                           "mensaje": f"OT {df.at[idx, COL_OT]} quedó fuera de sus zonas; no había mejor opción prioritaria."})

    # Evaluación unificada: antes de asignar Inspectores se separan los ET dirigidos a
    # Supervisión. Supervisión toma primero nuevos, críticos y TMO alto hasta completar
    # sus cupos; los excedentes quedan libres y luego pueden ser tomados por Inspectores.
    for t in ("AM", "PM"):
        restantes = list(supervisores or [])
        while restantes:
            mejor = None
            for sup in restantes:
                cfg = cfg_sup.get(sup.nombre, {})
                partner_sup = str(cfg.get("partner") or "").upper()
                zonas_sup = {norm_distrito(z) for z in cfg.get("zonas", [])}
                pool = df.index[disponibles_mask & (df["_turno"] == t) & (df[COL_AUDITOR] == "")].tolist()
                for idx in pool:
                    partner_et = str(df.at[idx, "_partner_sup"] or "").upper()
                    if partner_sup not in ("BETA", "ALFA") or partner_et != partner_sup:
                        continue
                    prioridad = 0 if df.at[idx, "_et_nuevo"] else 1 if df.at[idx, "_crit_sup"] else 2 if df.at[idx, "_tmo_sup"] else 3
                    if prioridad >= 3:
                        continue
                    fuera = bool(zonas_sup) and df.at[idx, "_dist_norm"] not in zonas_sup
                    candidato = (prioridad, fuera, idx, sup)
                    if mejor is None or candidato[:3] < mejor[:3]:
                        mejor = candidato
            if mejor is None:
                break
            prioridad, fuera, idx, sup = mejor
            _registrar_sup(sup, t, idx, prioridad, fuera)
            restantes.remove(sup)

    refs_am = {a.nombre: (a.lat, a.lon) for a in auditores}
    asign_am = _asignar_turno("AM", list(auditores), refs_am)
    for auditor in auditores:
        if auditor.nombre in asign_am:
            idx, dist = asign_am[auditor.nombre]
            _registrar(auditor, "AM", idx, dist)
        else:
            avisos.append({"auditor": auditor.nombre, "turno": "AM",
                            "mensaje": "No había actividades AM disponibles para asignar."})

    # --- 2.a AM obligatoria del inspector (Valeria, 02/11/2026) ---
    # Antes esta era una SUGERENCIA de backup que había que aceptar a mano;
    # ahora es una asignación real más, igual de obligatoria que la 1.a.
    # Se busca cerca de la 1.a AM del inspector (igual que el PM se busca
    # cerca de su AM), con el mismo criterio de prioridad por ET de arriba.
    refs_am2: dict[str, tuple[float, float]] = {}
    for a in auditores:
        if a.nombre in asign_am:
            idx_am, _ = asign_am[a.nombre]
            refs_am2[a.nombre] = (df.at[idx_am, "_lat"], df.at[idx_am, "_lon"])
        else:
            refs_am2[a.nombre] = (a.lat, a.lon)
    asign_am2 = _asignar_turno("AM", list(auditores), refs_am2)
    for auditor in auditores:
        if auditor.nombre in asign_am2:
            idx, dist = asign_am2[auditor.nombre]
            _registrar(auditor, "AM", idx, dist, extra=True)
        else:
            avisos.append({"auditor": auditor.nombre, "turno": "AM",
                            "mensaje": "No había una 2.a actividad AM disponible para asignar (quedó solo con 1)."})

    refs_pm: dict[str, tuple[float, float]] = {}
    for a in auditores:
        if a.nombre in asign_am:
            idx_am, _ = asign_am[a.nombre]
            refs_pm[a.nombre] = (df.at[idx_am, "_lat"], df.at[idx_am, "_lon"])
        else:
            refs_pm[a.nombre] = (a.lat, a.lon)
    asign_pm = _asignar_turno("PM", list(auditores), refs_pm)
    for auditor in auditores:
        if auditor.nombre in asign_pm:
            idx, dist = asign_pm[auditor.nombre]
            _registrar(auditor, "PM", idx, dist)
        else:
            avisos.append({"auditor": auditor.nombre, "turno": "PM",
                            "mensaje": "No había actividades PM disponibles para asignar."})

    # --- Supervisores: ET nuevo -> crítico -> TMO alto -> normal.
    # Los criterios de desempeño global, bajo y medio aplican solo a Inspectores.
    # Partner es una restricción dura. Zona desempata; si no hay actividad en zona, se asigna fuera.
    for t in ("AM", "PM"):
        restantes = [s for s in (supervisores or []) if not any(a.get("turno") == t for a in s.asignaciones)]
        while restantes:
            mejor = None  # (prioridad, fuera_zona, idx, supervisor)
            for sup in restantes:
                cfg = cfg_sup.get(sup.nombre, {})
                partner_sup = str(cfg.get("partner") or "").upper()
                zonas_sup = {norm_distrito(z) for z in cfg.get("zonas", [])}
                pool = df.index[disponibles_mask & (df["_turno"] == t) & (df[COL_AUDITOR] == "")].tolist()
                for idx in pool:
                    partner_et = str(df.at[idx, "_partner_sup"] or "").upper()
                    if partner_sup not in ("BETA", "ALFA") or partner_et != partner_sup:
                        continue
                    prioridad = 0 if df.at[idx, "_et_nuevo"] else 1 if df.at[idx, "_crit_sup"] else 2 if df.at[idx, "_tmo_sup"] else 3
                    fuera = bool(zonas_sup) and df.at[idx, "_dist_norm"] not in zonas_sup
                    candidato = (prioridad, fuera, idx, sup)
                    if mejor is None or candidato[:3] < mejor[:3]:
                        mejor = candidato
            if mejor is None:
                for sup in restantes:
                    avisos.append({"auditor": sup.nombre, "turno": t,
                                   "mensaje": f"No había actividades {t} de su partner disponibles para el supervisor."})
                break
            prioridad, fuera, idx, sup = mejor
            _registrar_sup(sup, t, idx, prioridad, fuera)
            restantes.remove(sup)

    # --- Backup (2.ª prioridad) -- 1 EXTRA por inspector, no 1 por actividad (Valeria,
    # 02/11/2026) ---
    # Antes se calculaba 1 backup POR CADA actividad asignada (1 AM + 1 PM). Ahora
    # que el inspector ya tiene 2 AM + 1 PM reales y fijas, Valeria pidió dejar
    # solo 1 backup EXTRA por inspector (no 1 por cada una de sus 3 actividades),
    # puesto donde mejor quede. Se evalúan las 3 opciones (cerca de cada una de sus
    # actividades) con el mismo orden de prioridad de siempre (top 5 del mes anterior
    # al final, ET sin auditorias, menos auditorias, mas cercana) y se deja la mejor,
    # escrita en "Backup OT"/"Backup motivo" de esa fila principal. Solo se elige entre
    # actividades SIN auditor (Valeria pidió el mismo día que también pudiera repetirse
    # con una orden ya asignada a un supervisor, pero quedó descartado por ahora).
    df["Backup OT"] = ""
    df["Backup motivo"] = ""
    usados_bk: set[int] = set()
    ets_bk: list[str] = []

    def _candidatos_backup(turno_p, et_p) -> list[int]:
        cands = []
        pool_turno = df.index[
            disponibles_mask & (df["_turno"] == turno_p) & (df[COL_AUDITOR] == "")
            & (~df["_bloq_dia"]) & (~df["_et_nuevo"])
            # El backup no rompe el maximo mensual: mejor sin backup que con un ET que ya cumplio.
            & ((df["_n_aud"] < MAX_AUDITORIAS_MES) | ((df["_desempeno_bajo"] | df["_desempeno_aud_bajo"] | df["_desempeno_aud_medio"]) & (df["_n_aud"] < MAX_DESEMPENO_MES)))
            & ((~(df["_desempeno_bajo"] | df["_desempeno_aud_bajo"] | df["_desempeno_aud_medio"])) | (df["_n_sem"] < df["_tope_sem_desempeno"]))
        ].tolist()
        for i in pool_turno:
            if i in usados_bk:
                continue
            et_i = str(df.at[i, COL_ESPECIALISTA]) if COL_ESPECIALISTA in df.columns else ""
            if et_i.strip() and (any(mismo_tecnico(et_i, e) for e in ets_bk)
                                 or (et_p.strip() and mismo_tecnico(et_i, et_p))):
                continue
            cands.append(i)
        return cands

    for auditor in (auditores if GENERAR_BACKUPS else ()):
        opciones = []  # [(p_idx, b_idx, b_dist, top_prev, n_aud)]
        for asign in auditor.asignaciones:
            p_idx = asign.get("_idx")
            if p_idx is None:
                continue
            turno_p = df.at[p_idx, "_turno"]
            et_p = str(df.at[p_idx, COL_ESPECIALISTA]) if COL_ESPECIALISTA in df.columns else ""
            candidatos = _candidatos_backup(turno_p, et_p)
            candidatos = [i for i in candidatos if df.at[i, "_dist_norm"] not in rset.get(auditor.nombre, ())]
            b_idx, b_dist = elegir(candidatos, df.at[p_idx, "_lat"], df.at[p_idx, "_lon"])
            if b_idx is not None:
                opciones.append((p_idx, b_idx, b_dist, bool(df.at[b_idx, "_top_prev"]), int(df.at[b_idx, "_n_aud"])))
        if not opciones:
            continue
        # Entre las opciones evaluadas (una por cada actividad del inspector), se
        # queda con la mejor: mismo orden de prioridad (no-top5 primero, menos
        # auditorias primero, mas cercana al final).
        opciones.sort(key=lambda o: (o[3], o[4], o[2]))
        p_idx, b_idx, b_dist, _, n_aud = opciones[0]
        usados_bk.add(b_idx)
        if COL_ESPECIALISTA in df.columns and str(df.at[b_idx, COL_ESPECIALISTA]).strip():
            ets_bk.append(str(df.at[b_idx, COL_ESPECIALISTA]))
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

    # Avisos informativos: actividades de inspectores que quedaron fuera de sus zonas.
    for au in auditores:
        zs = zset.get(au.nombre)
        if not zs:
            continue
        for asg in au.asignaciones:
            i = asg.get("_idx")
            if i is not None and df.at[i, "_dist_norm"] not in zs:
                avisos.append({"auditor": au.nombre, "turno": asg["turno"],
                               "mensaje": f"OT {df.at[i, COL_OT]} ({df.at[i, COL_DISTRITO]}) quedó FUERA de sus zonas: no había otra en sus distritos; se tomó la más cercana."})

    # Avisos: asignaciones que rompen el maximo mensual por falta de otro ET.
    if COL_ESPECIALISTA in df.columns:
        for i in df.index[(df[COL_AUDITOR] != "") & (~df["_ya_asignado"]) & (~df[COL_AUDITOR].isin(_nombres_sup))]:
            n_mes = int(df.at[i, "_n_aud"])
            motivos = []
            if n_mes >= MAX_AUDITORIAS_MES and not (df.at[i, "_desempeno_bajo"] or df.at[i, "_desempeno_aud_bajo"] or df.at[i, "_desempeno_aud_medio"]):
                motivos.append(f"ya tiene {n_mes} auditorías este mes")
            if motivos:
                avisos.append({"auditor": df.at[i, COL_AUDITOR], "turno": df.at[i, "_turno"],
                               "mensaje": f"OT {df.at[i, COL_OT]} ({df.at[i, COL_ESPECIALISTA]}): " + " y ".join(motivos)
                                          + " -- no había otro ET disponible en el turno."})
    return df, avisos


def construir_resumen(auditores: list[Auditor]) -> pd.DataFrame:
    filas = []
    for a in auditores:
        if not a.asignaciones:
            filas.append({"Auditor": a.nombre, "Turno": "-", "OT": "-", "Cliente": "-",
                          "Distrito": "-", "Dirección": "-", "Distancia (km)": "-", "Grupo": "-",
                          "Auditorías ET (mes)": "-", "2.a AM": "-"})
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
                # "2.a AM" (Valeria, 02/11/2026): marca cuál de las 2 filas AM
                # del inspector es la 2.a obligatoria (antes era "backup").
                "2.a AM": "Sí" if asign.get("extra") else "",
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
    ap.add_argument(
        "--ets-nuevos",
        default=str(ETS_NUEVOS_DEFAULT),
        help="dashboard/data/ets_nuevos.json -- ETs nuevos: no se asignan a inspectores (si a supervisores).",
    )
    ap.add_argument(
        "--zonas",
        default=str(ZONAS_JSON_DEFAULT),
        help="dashboard/data/zonas.json -- distritos prioritarios por inspector (si no existe, se usan los de ZONAS_DEFAULT).",
    )
    ap.add_argument(
        "--criterios-supervision",
        default=str(CRITERIOS_SUP_DEFAULT),
        help="dashboard/data/criterios_supervision.json -- prioridades, partners y zonas de supervisores.",
    )
    ap.add_argument(
        "--fecha", default="",
        help="Fecha (YYYY-MM-DD) de la agenda que se esta armando. De ella salen la semana (lunes-domingo) y el mes "
             "para las reglas 1 por semana / 4 por mes. Por defecto, hoy (hora de Lima).",
    )
    args = ap.parse_args()
    fecha = datetime.strptime(args.fecha, "%Y-%m-%d").date() if args.fecha else _hoy_lima()

    df = cargar_actividades(Path(args.entrada))
    auditores = cargar_auditores(Path(args.auditores))
    conteo_tecnicos = conteo_auditorias_por_tecnico_mes(Path(args.formulario_json), fecha)
    conteo_semana = conteo_auditorias_por_tecnico_semana(Path(args.formulario_json), fecha)
    top_prev = top_auditados_mes_anterior(Path(args.formulario_json), fecha=fecha)
    supervisores = cargar_supervisores(Path(args.supervisores))
    ets_nuevos = cargar_ets_nuevos(Path(args.ets_nuevos), fecha)
    criterios_sup = cargar_criterios_supervision(Path(args.criterios_supervision))
    criticos_sup, tmo_sup, partners_et = datos_supervision(
        Path(args.formulario_json), fecha, criterios_sup, Path(args.ets_nuevos)
    )
    desempeno_aud_bajo, desempeno_aud_medio = desempeno_auditoria_dos_meses(Path(args.formulario_json), fecha)
    df_resultado, avisos = asignar(df, auditores, conteo_tecnicos, top_prev, supervisores,
                                   conteo_semana=conteo_semana, ets_nuevos=ets_nuevos,
                                   zonas=cargar_zonas(Path(args.zonas)), criterios_supervision=criterios_sup,
                                   criticos_supervision=criticos_sup, tmo_supervision=tmo_sup,
                                   partners_et=partners_et,
                                   restricciones_distrito=cargar_restricciones_distrito(Path(args.zonas)),
                                   fecha_asignacion=fecha, desempeno_aud_bajo=desempeno_aud_bajo,
                                   desempeno_aud_medio=desempeno_aud_medio)

    cols_salida = REQUIRED_COLS + [c for c in [COL_ESTADO, COL_ESPECIALISTA, COL_GRUPO, "Criterio supervisión", "Backup OT", "Backup motivo"] if c in df_resultado.columns]
    df_final = df_resultado[cols_salida]
    df_resumen = construir_resumen(auditores + supervisores)

    salida = Path(args.salida)
    salida.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(salida, engine="openpyxl") as writer:
        df_final.to_excel(writer, sheet_name="Actividades", index=False)
        df_resumen.to_excel(writer, sheet_name="Resumen_Asignacion", index=False)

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
    if ets_nuevos:
        print("ETs nuevos (no se asignan a inspectores): " + ", ".join(ets_nuevos))
    print(f"Reglas de frecuencia (agenda {fecha}): 1 por dia; ET regulares max {MAX_AUDITORIAS_MES}/mes, "
          f"lo semanal regular solo alerta. Desempeno global/bajo max {MAX_DESEMPENO_SEMANA}/semana y "
          f"{MAX_DESEMPENO_MES}/mes; medio max {MAX_DESEMPENO_MEDIO_SEMANA}/semana y {MAX_DESEMPENO_MES}/mes. "
          f"ET ya auditados esta semana: {len(conteo_semana)}")
    print(f"Supervisores con asignacion automatica: {len(supervisores)}" + (" (" + ", ".join(s.nombre for s in supervisores) + ")" if supervisores else ""))
    n_bk = int((df_final["Backup OT"].astype(str).str.strip() != "").sum()) if "Backup OT" in df_final.columns else 0
    print(f"Backups: {'habilitados' if GENERAR_BACKUPS else 'desactivados'}; candidatos definidos: {n_bk}.")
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
