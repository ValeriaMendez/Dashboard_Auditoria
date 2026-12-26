# -*- coding: utf-8 -*-
"""
scripts/leer_base_sharepoint.py  (Valeria, 09/11/2026)

Lee la base de OFSC que deja Operations BI en SharePoint (base_ofsc_auditoria.xlsx: una fila por
ACTIVIDAD/aid, se actualiza cada 30 min) y arma el mismo "reducido" que hoy arma
download_ofsc.py + reduce_export.py (11 columnas), para que assign_auditors.py y el resto
del flujo sigan SIN CAMBIOS.

  python scripts/leer_base_sharepoint.py --salida data/output/reducido_2026-11-10.xlsx --dias-adelante 1
  python scripts/leer_base_sharepoint.py --salida ... --fecha 2026-11-10 --archivo C:\\ruta\\base_ofsc_auditoria.xlsx

DE DONDE LEE EL ARCHIVO (en este orden):
  1) --archivo RUTA              copia local (OneDrive sincronizado o descarga manual). No necesita permisos.
  2) --url / env BASE_OFSC_URL   enlace de SharePoint:
       a) con GRAPH_TENANT_ID + GRAPH_CLIENT_ID + GRAPH_CLIENT_SECRET -> Microsoft Graph con permisos de
          APLICACION (requiere el consentimiento de TI). Es la opcion recomendada.
       b) sin esas variables -> descarga directa del enlace (solo sirve si el enlace es "Cualquier persona
          con el vinculo"; ojo: el archivo trae nombres y direcciones de clientes).

CODIGOS DE SALIDA (run_daily / actualizar_ordenes los usan para caer al respaldo de OFSC):
  0 = listo      2 = no se pudo leer / archivo viejo / columnas distintas      3 = no hay filas de esa fecha

Que replica de reduce_export.py, en el MISMO orden:
  sin clientes "PRUEBA" -> si un cliente tiene fila cancelada y otra viva se quita la cancelada ->
  solo Instalacion (sin Reparacion/Postventa) -> solo red WINET -> --excluir-ot.
  Estados con el mismo vocabulario de siempre (finalizada / iniciada / pendiente / en ruta /
  no realizado / cancelada / suspendida / reprogramada).
Diferencias por ser un archivo historico (todas las fechas, una fila por actividad):
  se filtra por fecha_programada y, si en esa fecha hay 2 actividades (aid) de la misma OT, se queda la ultima.
"""
import argparse
import base64
import os
import re
import sys
import time
import unicodedata
from datetime import datetime, timedelta, timezone
from pathlib import Path
from zoneinfo import ZoneInfo

import pandas as pd
import requests

LIMA = ZoneInfo("America/Lima")

# Mismo orden/nombres que el "reducido" del flujo actual (8 obligatorias + 3 opcionales).
COLUMNAS_SALIDA = [
    "Nombre", "Dirección", "Intervalo de tiempo", "Orden de trabajo", "Producto/Plan contratado",
    "Coordenadas", "Distrito", "Auditor", "Estado de actividad", "Especialista Técnico", "Grupo",
]
# Sin estas columnas no se puede armar la agenda: si Operations BI renombra algo, se corta con mensaje claro.
COLUMNAS_OBLIGATORIAS = [
    "work_order", "status_label", "fecha_programada", "rango_horario", "especialista_nombre",
    "cliente_nombre", "direccion", "sale_latitude", "sale_longitude", "tipo_actividad", "plan",
]
ESTADOS = {
    "completado": "finalizada", "finalizado": "finalizada", "finalizada": "finalizada",
    "pendiente": "pendiente", "iniciado": "iniciada", "iniciada": "iniciada",
    "en ruta": "en ruta", "cancelado": "cancelada", "cancelada": "cancelada",
    "suspendido": "suspendida", "suspendida": "suspendida", "no realizado": "no realizado",
    "reprogramado": "reprogramada", "reprogramada": "reprogramada",
}
ESTADOS_NO_VIVOS = {"cancelada"}
RE_TECNICO = re.compile(r"^(BETA|ALFAC?)_", re.I)   # "ALFA_APELLIDO NOMBRE": ya tiene tecnico; "BETA Norte"/"CALIDAD_CAMPO" = cola
CONECTORES = {"de", "del", "la", "las", "los", "el", "y"}


class ErrorFuente(Exception):
    """No se pudo leer el archivo (red, permisos, archivo viejo, columnas)."""


def _norm(s):
    s = unicodedata.normalize("NFKD", str(s if s is not None else "")).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", s).strip().lower()


def log(msg):
    print(f"[SharePoint] {msg}", flush=True)


# ---------------------------------------------------------------- obtener el archivo
def _codificar_enlace(url):
    """Formato que pide Graph para /shares: 'u!' + base64url(url) sin '='."""
    return "u!" + base64.urlsafe_b64encode(url.encode("utf-8")).decode("ascii").rstrip("=")


def _pedir(url, headers, **kw):
    """GET con 3 reintentos (429 y 5xx). Cualquier otro error corta de inmediato."""
    ultimo = None
    for i in range(3):
        try:
            r = requests.get(url, headers=headers, timeout=90, **kw)
            if r.status_code in (429, 500, 502, 503, 504):
                ultimo = f"HTTP {r.status_code}"
                time.sleep(5 * (i + 1))
                continue
            if r.status_code in (401, 403):
                raise ErrorFuente(f"SharePoint respondio {r.status_code}: no hay permiso sobre el archivo (¿consentimiento de TI o enlace sin acceso?).")
            if r.status_code == 404:
                raise ErrorFuente("SharePoint respondio 404: el enlace ya no existe o no fue compartido con la aplicacion.")
            r.raise_for_status()
            return r
        except requests.RequestException as e:
            ultimo = str(e)
            time.sleep(3 * (i + 1))
    raise ErrorFuente(f"No se pudo consultar SharePoint despues de 3 intentos ({ultimo}).")


def _token_graph():
    faltan = [v for v in ("GRAPH_TENANT_ID", "GRAPH_CLIENT_ID", "GRAPH_CLIENT_SECRET") if not os.environ.get(v)]
    if faltan:
        raise ErrorFuente("Faltan variables para Graph: " + ", ".join(faltan))
    import msal
    app = msal.ConfidentialClientApplication(
        os.environ["GRAPH_CLIENT_ID"],
        authority=f"https://login.microsoftonline.com/{os.environ['GRAPH_TENANT_ID']}",
        client_credential=os.environ["GRAPH_CLIENT_SECRET"],
    )
    r = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
    if "access_token" not in r:
        raise ErrorFuente("Graph no dio token: " + str(r.get("error_description") or r.get("error"))[:200])
    return r["access_token"]


def _guardar_descarga(contenido, destino):
    if len(contenido) < 1000:
        raise ErrorFuente(f"El archivo bajado pesa solo {len(contenido)} bytes: parece vacio.")
    if not contenido.startswith(b"PK"):
        raise ErrorFuente("Lo que bajo no es un Excel (.xlsx). Si el enlace pide iniciar sesion, hay que usar Graph o un enlace 'Cualquier persona con el vinculo'.")
    destino = Path(destino)
    destino.parent.mkdir(parents=True, exist_ok=True)
    destino.write_bytes(contenido)
    return destino


def descargar_graph(url, destino):
    """Baja el archivo del enlace de SharePoint con Graph. Devuelve (ruta, modificado_utc)."""
    h = {"Authorization": "Bearer " + _token_graph()}
    base = "https://graph.microsoft.com/v1.0/shares/" + _codificar_enlace(url) + "/driveItem"
    meta = _pedir(base + "?$select=name,size,lastModifiedDateTime", h).json()
    mod = datetime.fromisoformat(meta["lastModifiedDateTime"].replace("Z", "+00:00"))
    cont = _pedir(base + "/content", h, allow_redirects=True).content
    return _guardar_descarga(cont, destino), mod


def descargar_directo(url, destino):
    """Descarga el enlace tal cual (sin Graph). Devuelve (ruta, modificado_utc o None si el servidor no lo dice)."""
    u = url if "download=1" in url else url + ("&" if "?" in url else "?") + "download=1"
    r = _pedir(u, {"User-Agent": "Mozilla/5.0"}, allow_redirects=True)
    mod = None
    lm = getattr(r, "headers", {}).get("Last-Modified") if hasattr(r, "headers") else None
    if lm:
        try:
            mod = datetime.strptime(lm, "%a, %d %b %Y %H:%M:%S GMT").replace(tzinfo=timezone.utc)
        except ValueError:
            mod = None
    return _guardar_descarga(r.content, destino), mod


def obtener_archivo(a):
    """Devuelve (ruta_local, modificado_utc|None, texto_origen, antiguedad|None).
    Si el archivo es mas viejo que --max-antiguedad-min espera una version nueva hasta --esperar-min."""
    g = lambda k, d=None: getattr(a, k, d)
    max_min, esperar = g("max_antiguedad_min", 60), g("esperar_min", 0)
    limite = timedelta(minutes=max_min)
    fin_espera = time.time() + esperar * 60
    while True:
        if g("archivo"):
            ruta = Path(g("archivo"))
            if not ruta.exists():
                raise ErrorFuente(f"No existe el archivo: {ruta}")
            mod = datetime.fromtimestamp(ruta.stat().st_mtime, tz=timezone.utc)
            origen = f"archivo local {ruta}"
        else:
            url = g("url") or os.environ.get("BASE_OFSC_URL", "")
            if not url:
                raise ErrorFuente("No hay origen: pasa --archivo o --url (o la variable BASE_OFSC_URL).")
            destino = g("copia_local") or "data/input/base_ofsc_auditoria.xlsx"
            if all(os.environ.get(v) for v in ("GRAPH_TENANT_ID", "GRAPH_CLIENT_ID", "GRAPH_CLIENT_SECRET")):
                ruta, mod = descargar_graph(url, destino)
                origen = "SharePoint (Graph)"
            else:
                ruta, mod = descargar_directo(url, destino)
                origen = "SharePoint (enlace directo)"
        antig = (datetime.now(timezone.utc) - mod) if mod else None
        if antig is None:
            log("Aviso: no se pudo saber cuando se actualizo el archivo; no se revisa su antiguedad.")
            return ruta, mod, origen, antig
        if max_min <= 0 or antig <= limite:
            return ruta, mod, origen, antig
        if time.time() >= fin_espera:
            raise ErrorFuente(f"El archivo tiene {int(antig.total_seconds() // 60)} min sin actualizarse (maximo {max_min}).")
        log(f"Archivo con {int(antig.total_seconds() // 60)} min de antiguedad; espero una version mas nueva...")
        time.sleep(60)


def leer_hoja(ruta, hoja=None):
    try:
        return pd.read_excel(ruta, sheet_name=hoja or 0, dtype=str)
    except Exception as e:  # archivo danado, abierto a medias o que no es xlsx
        raise ErrorFuente(f"No se pudo abrir el Excel: {e}")


# ---------------------------------------------------------------- armar el reducido
def _a_fecha(serie):
    """fecha_programada -> date. Acepta fecha de Excel (2026-11-10 00:00:00), texto dd/mm/aaaa, aaaa-mm-dd
    y numero de serie de Excel (46336). Lo que no se entienda queda en blanco."""
    s = serie.astype(str).str.strip()
    out = pd.Series(pd.NaT, index=s.index, dtype="datetime64[ns]")
    iso = s.str.match(r"^\d{4}-\d{2}-\d{2}")
    out[iso] = pd.to_datetime(s[iso].str[:10], format="%Y-%m-%d", errors="coerce")
    dmy = s.str.match(r"^\d{1,2}/\d{1,2}/\d{4}")
    out[dmy] = pd.to_datetime(s[dmy].str.extract(r"^(\d{1,2}/\d{1,2}/\d{4})")[0], format="%d/%m/%Y", errors="coerce")
    num = pd.to_numeric(s.where(s.str.match(r"^\d+(\.\d+)?$")), errors="coerce")
    serie_excel = num.between(30000, 80000)
    out[serie_excel] = pd.to_datetime("1899-12-30") + pd.to_timedelta(num[serie_excel].astype(float), unit="D")
    return out.dt.date.astype("object")


def _titulo_distrito(d):
    """'SAN JUAN DE LURIGANCHO' -> 'San Juan de Lurigancho' (canon_distrito lo termina de normalizar)."""
    d = str(d).strip()
    if d in ("", "nan", "None"):
        return ""
    pal = d.split()
    return " ".join(p.lower() if (i > 0 and p.lower() in CONECTORES) else p.capitalize() for i, p in enumerate(pal))


def _turno(x):
    # En el archivo hay "PM Hogar (13:00-18:00)" (4 filas): se lleva a AM/PM estandar.
    t = str(x).strip().upper()
    if t.startswith("AM"):
        return "AM (09:00-13:00)"
    if t.startswith("PM"):
        return "PM (13:00-18:00)"
    return str(x).strip()


def construir_reducido(df, fecha, excluir_ot=()):
    """df = hoja completa; fecha = datetime.date. Devuelve (reducido, resumen_dict)."""
    df = df.copy()
    df.columns = [_norm(c).replace(" ", "_") for c in df.columns]
    faltan = [c for c in COLUMNAS_OBLIGATORIAS if c not in df.columns]
    if faltan:
        raise ErrorFuente("Al archivo le faltan columnas (¿Operations BI las renombro?): " + ", ".join(faltan))
    for c in ("network_owner", "aid", "ubigeo", "province", "district", "district.1"):
        if c not in df.columns:
            df[c] = ""
    r = {"filas_archivo": len(df)}

    df["_fecha"] = _a_fecha(df["fecha_programada"])
    df = df[df["_fecha"] == fecha]
    r["de_la_fecha"] = len(df)

    df["_estado"] = df["status_label"].map(lambda s: ESTADOS.get(_norm(s), _norm(s)))
    df["_ot"] = df["work_order"].astype(str).str.strip()
    df["_nombre"] = df["cliente_nombre"].astype(str).str.strip()

    # 1) clientes de prueba (como reduce_export.py: Nombre empieza con PRUEBA)
    df = df[~df["_nombre"].map(_norm).str.startswith("prueba")]

    # 2) una OT con 2 actividades en la misma fecha: se queda la ultima (aid mas alto), igual que en OFSC
    df["_aid"] = pd.to_numeric(df["aid"], errors="coerce").fillna(-1)
    antes = len(df)
    df = df.sort_values("_aid").drop_duplicates("_ot", keep="last")
    r["duplicadas_por_aid"] = antes - len(df)

    # 3) mismo cliente con fila cancelada y otra viva: se quita la cancelada (ANTES de filtrar tipo/red, como reduce_export.py)
    es_canc = df["_estado"].isin(ESTADOS_NO_VIVOS)
    viva_del_cliente = (~es_canc).groupby(df["_nombre"]).transform("any")
    mas_de_una = df.groupby("_nombre")["_nombre"].transform("size") > 1
    quitar = es_canc & mas_de_una & viva_del_cliente
    r["canceladas_quitadas"] = int(quitar.sum())
    df = df[~quitar]

    # 4) solo instalaciones
    df = df[df["tipo_actividad"].map(_norm).str.contains("instalacion", na=False)]
    r["instalaciones"] = len(df)

    # 5) solo red WINET (si la columna viene vacia no se filtra)
    if df["network_owner"].map(_norm).ne("").any():
        winet = df["network_owner"].map(_norm).str.contains("winet", na=False)
        r["otra_red_excluidas"] = int((~winet).sum())
        df = df[winet]
    else:
        r["otra_red_excluidas"] = 0
    r["winet"] = len(df)

    if excluir_ot:
        df = df[~df["_ot"].isin({str(o).strip() for o in excluir_ot})]

    r["estados_raros"] = sorted(set(df.loc[~df["_estado"].isin(ESTADOS.values()), "_estado"]))

    def _coord(row):
        la, lo = str(row["sale_latitude"]).strip(), str(row["sale_longitude"]).strip()
        return f"{la},{lo}" if la not in ("", "nan", "None") and lo not in ("", "nan", "None") else ""

    def _distrito(row):
        # Solo el nombre del distrito (el ubigeo y la provincia vienen en sus propias columnas).
        d = str(row["district"]).strip()
        if d in ("", "nan", "None"):
            d = str(row["district.1"]).strip()
        return _titulo_distrito(d)

    out = pd.DataFrame({
        "Nombre": df["_nombre"],
        "Dirección": df["direccion"].fillna("").astype(str).str.strip().replace("nan", ""),
        "Intervalo de tiempo": df["rango_horario"].map(_turno),
        "Orden de trabajo": df["_ot"],
        "Producto/Plan contratado": df["plan"].fillna("").astype(str).str.strip(),
        "Coordenadas": df.apply(_coord, axis=1) if len(df) else "",
        "Distrito": df.apply(_distrito, axis=1) if len(df) else "",
        "Auditor": "",
        "Estado de actividad": df["_estado"],
        "Especialista Técnico": df["especialista_nombre"].fillna("").astype(str).str.strip().replace("nan", ""),
        "Grupo": "",
    })[COLUMNAS_SALIDA]
    out = out.sort_values(["Intervalo de tiempo", "Orden de trabajo"], kind="stable").reset_index(drop=True)
    r["filas_salida"] = len(out)
    r["con_tecnico"] = int(out["Especialista Técnico"].map(lambda s: bool(RE_TECNICO.match(s))).sum()) if len(out) else 0
    r["estados"] = out["Estado de actividad"].value_counts().to_dict()
    r["turnos"] = out["Intervalo de tiempo"].str[:2].value_counts().to_dict()
    return out, r


def resumen_a_log(r, fecha):
    log(f"Fecha {fecha:%Y-%m-%d}: archivo {r['filas_archivo']} filas -> de esa fecha {r['de_la_fecha']} -> instalaciones {r['instalaciones']} "
        f"-> WINET {r['winet']} -> reducido {r['filas_salida']}")
    if r["otra_red_excluidas"]:
        log(f"Aviso: {r['otra_red_excluidas']} instalaciones de otra red (no WINET) quedaron fuera.")
    if r["duplicadas_por_aid"]:
        log(f"{r['duplicadas_por_aid']} OT tenian 2 actividades ese dia: me quede con la ultima (aid mas alto).")
    if r["canceladas_quitadas"]:
        log(f"{r['canceladas_quitadas']} canceladas quitadas porque el cliente tiene otra orden viva.")
    if r["estados_raros"]:
        log(f"Aviso: estados nuevos que no conocia (pasaron tal cual, en minusculas): {r['estados_raros']}")
    log(f"Turnos {r['turnos']} | estados {r['estados']}")
    if r["filas_salida"]:
        pct = r["con_tecnico"] / r["filas_salida"]
        log(f"Con tecnico asignado (ALFA_/BETA_): {r['con_tecnico']} de {r['filas_salida']} ({pct:.0%})")


def main(argv=None):
    p = argparse.ArgumentParser(description="Arma el reducido del dia desde la base de OFSC en SharePoint.")
    p.add_argument("--salida", required=True, help="xlsx reducido que se genera")
    p.add_argument("--fecha", help="AAAA-MM-DD de la agenda (gana sobre --dias-adelante)")
    p.add_argument("--dias-adelante", type=int, default=1, help="0 = hoy, 1 = manana (hora de Lima)")
    p.add_argument("--archivo", help="copia local de base_ofsc_auditoria.xlsx")
    p.add_argument("--url", help="enlace de SharePoint (o variable BASE_OFSC_URL)")
    p.add_argument("--copia-local", default="data/input/base_ofsc_auditoria.xlsx", help="donde se guarda lo bajado de SharePoint (esta en .gitignore)")
    p.add_argument("--hoja", default=None, help="nombre de la hoja (por defecto la primera)")
    p.add_argument("--max-antiguedad-min", type=int, default=60, help="si el archivo es mas viejo, error 2 (0 = no revisar)")
    p.add_argument("--esperar-min", type=int, default=0, help="minutos que espera a que salga una version mas nueva antes de fallar")
    p.add_argument("--min-pct-tecnico", type=float, default=0.0, help="0-1: si menos de este %% de la agenda tiene tecnico (ALFA_/BETA_), error 2")
    p.add_argument("--excluir-ot", default="", help="OT separadas por coma")
    a = p.parse_args(argv)

    hoy = datetime.now(LIMA).date()
    fecha = datetime.strptime(a.fecha, "%Y-%m-%d").date() if a.fecha else hoy + timedelta(days=a.dias_adelante)
    try:
        ruta, mod, origen, antig = obtener_archivo(a)
        cuando = (f"modificado hace {int(antig.total_seconds() // 60)} min ({mod.astimezone(LIMA):%d/%m %H:%M} hora Lima)" if antig is not None else "antiguedad desconocida")
        log(f"Origen: {origen} | {cuando}")
        out, r = construir_reducido(leer_hoja(ruta, a.hoja), fecha, [x.strip() for x in a.excluir_ot.split(",") if x.strip()])
    except ErrorFuente as e:
        print(f"[SharePoint] ERROR: {e}", file=sys.stderr, flush=True)
        return 2

    resumen_a_log(r, fecha)
    if not r["filas_salida"]:
        print(f"[SharePoint] No hay actividades para {fecha:%Y-%m-%d} en el archivo.", file=sys.stderr, flush=True)
        return 3
    pct = r["con_tecnico"] / r["filas_salida"]
    if pct < a.min_pct_tecnico:
        print(f"[SharePoint] ERROR: solo {pct:.0%} de la agenda tiene tecnico (minimo {a.min_pct_tecnico:.0%}): el archivo aun no refleja la asignacion de OFSC.",
              file=sys.stderr, flush=True)
        return 2

    salida = Path(a.salida)
    salida.parent.mkdir(parents=True, exist_ok=True)
    out.to_excel(salida, index=False, sheet_name="Actividades")
    log(f"Reducido guardado: {salida} ({len(out)} filas)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
