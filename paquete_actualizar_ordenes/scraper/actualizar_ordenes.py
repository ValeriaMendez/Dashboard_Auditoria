#!/usr/bin/env python3
"""
actualizar_ordenes.py
---------------------
Boton "Actualizar ordenes" del dashboard (Valeria, 09/11/2026). Hace lo mismo que
scraper/verificar_cortes.py -- el boton "Actualizar info de OFSC", que se queda igual -- pero
SIN entrar a OFSC: lee la base que deja Operations BI en SharePoint (base_ofsc_auditoria.xlsx,
se actualiza cada ~30 min, una fila por actividad) con scripts/leer_base_sharepoint.py.

Que hace (igual que verificar_cortes.py, y como ese NO reasigna nada ni toca reasignaciones.json):
  1. Estado mas fresco de CADA OT de la agenda -> dashboard/data/estados.json   {fecha: {ot: estado}}
     (una OT de la agenda que ya no aparece en el archivo se trata como "cancelada", mismo criterio de siempre).
  2. ET (Especialista Tecnico) mas fresco -> dashboard/data/especialistas.json   {fecha: {ot: ET}}
     (solo las OT donde el archivo trae especialista; si viene vacio no se sobreescribe).
  3. Ordenes NUEVAS (estan en el archivo para esa fecha y no en la agenda armada a las 18:05) ->
     dashboard/data/nuevas_ordenes.json   {fecha: [actividad, ...]} -- entran al pool SIN auditor y se
     descartan las que nacen canceladas/suspendidas/reprogramadas.
  4. Solo informativo: lista las OT ya asignadas a alguien cuyo estado cayo (cancelada/suspendida/reprogramada).

Que fecha actualiza: la de dashboard/data/latest.json -- si es HOY o una fecha posterior (maximo 7 dias,
ej. la agenda de manana armada a las 18:05). Si latest.json trae una fecha ya pasada no hace nada.

Protecciones (el archivo es de otra area, no lo controlamos):
  - Archivo viejo (mas de --max-antiguedad-min sin actualizarse) -> error y NO se modifica nada.
  - Columnas renombradas / archivo danado / sin filas de esa fecha -> error y NO se modifica nada.
  - Si el archivo trae menos de la mitad de las OT de la agenda (version incompleta) -> error y NO se
    modifica nada, para no marcar "cancelada" a toda la agenda. --forzar lo salta.

Uso:
    python scraper/actualizar_ordenes.py                              # SharePoint (env BASE_OFSC_URL [+ GRAPH_*])
    python scraper/actualizar_ordenes.py --archivo "C:\\ruta\\base_ofsc_auditoria.xlsx"   # copia local
Codigos de salida: 0 = listo (o nada que hacer)   2 = no se pudo leer / archivo viejo o incompleto
"""
from __future__ import annotations

import argparse
import json
import sys
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))
import leer_base_sharepoint as lb  # noqa: E402
from exportar_json_dashboard import construir_actividades  # noqa: E402

LIMA_TZ = ZoneInfo("America/Lima")
ESTADOS_INVALIDOS = {"cancelada", "suspendida", "reprogramada"}
MAX_DIAS_ADELANTE = 7


def cargar_json(path: Path, default):
    if not path.exists():
        return default
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return default


def guardar_json(path: Path, datos) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(datos, ensure_ascii=False, indent=2), encoding="utf-8")


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Actualiza estados, ET y ordenes nuevas desde la base de SharePoint.")
    ap.add_argument("--archivo", help="copia local de base_ofsc_auditoria.xlsx (si no, SharePoint)")
    ap.add_argument("--url", help="enlace de SharePoint (o variable BASE_OFSC_URL)")
    ap.add_argument("--datos", default=str(ROOT / "dashboard" / "data"), help="carpeta con latest.json, estados.json, etc.")
    ap.add_argument("--copia-local", default=str(ROOT / "data" / "input" / "base_ofsc_auditoria.xlsx"))
    ap.add_argument("--hoja", default=None)
    ap.add_argument("--hoy", help="AAAA-MM-DD para simular otro dia (pruebas); por defecto la fecha de Lima")
    ap.add_argument("--max-antiguedad-min", type=int, default=120, help="si el archivo es mas viejo, error 2 (0 = no revisar)")
    ap.add_argument("--esperar-min", type=int, default=0)
    ap.add_argument("--excluir-ot", default="", help="OT separadas por coma")
    ap.add_argument("--forzar", action="store_true", help="seguir aunque el archivo traiga menos de la mitad de las OT de la agenda")
    a = ap.parse_args(argv)

    ahora = datetime.now(LIMA_TZ)
    hoy = a.hoy or ahora.strftime("%Y-%m-%d")
    datos = Path(a.datos)
    latest_path = datos / "latest.json"
    estados_path = datos / "estados.json"
    especialistas_path = datos / "especialistas.json"
    nuevas_path = datos / "nuevas_ordenes.json"
    reasign_path = datos / "reasignaciones.json"

    latest = cargar_json(latest_path, None)
    fecha = latest.get("fecha") if isinstance(latest, dict) else None
    if not fecha:
        print("AVISO: dashboard/data/latest.json no tiene agenda -- no hay nada que actualizar.")
        return 0
    if fecha < hoy:
        print(f"AVISO: latest.json trae la agenda del {fecha}, anterior a hoy ({hoy}) -- no hay nada que actualizar.")
        return 0
    dias = (datetime.strptime(fecha, "%Y-%m-%d").date() - datetime.strptime(hoy, "%Y-%m-%d").date()).days
    if dias > MAX_DIAS_ADELANTE:
        print(f"AVISO: la agenda de latest.json ({fecha}) es de dentro de {dias} dias -- no se actualiza.")
        return 0
    actividades = latest.get("actividades", [])
    info_actividad = {str(x.get("ot", "")).strip(): x for x in actividades if str(x.get("ot", "")).strip()}
    ots = list(info_actividad)
    if not ots:
        print(f"AVISO: la agenda del {fecha} no tiene actividades -- no hay nada que actualizar.")
        return 0

    # ---- leer el archivo y armar el "reducido" de esa fecha (mismos filtros que reduce_export.py)
    try:
        ruta, mod, origen, antig = lb.obtener_archivo(a)
        cuando = (f"modificado hace {int(antig.total_seconds() // 60)} min ({mod.astimezone(LIMA_TZ):%d/%m %H:%M} hora Lima)"
                  if antig is not None else "antiguedad desconocida")
        lb.log(f"Origen: {origen} | {cuando}")
        df, r = lb.construir_reducido(
            lb.leer_hoja(ruta, a.hoja), datetime.strptime(fecha, "%Y-%m-%d").date(),
            [x.strip() for x in a.excluir_ot.split(",") if x.strip()],
        )
    except lb.ErrorFuente as e:
        print(f"ERROR: {e} No se modifico nada.", file=sys.stderr)
        return 2
    lb.resumen_a_log(r, datetime.strptime(fecha, "%Y-%m-%d").date())
    if df.empty:
        print(f"ERROR: el archivo no trae ninguna instalacion para {fecha}. No se modifico nada.", file=sys.stderr)
        return 2

    estado_fresco: dict[str, str] = {}
    et_fresco: dict[str, str] = {}
    for _, row in df.iterrows():
        ot = str(row.get("Orden de trabajo", "")).strip()
        if ot:
            estado_fresco[ot] = str(row.get("Estado de actividad", "")).strip().lower()
            et = str(row.get("Especialista Técnico", "")).strip()
            if et:
                et_fresco[ot] = et

    # Proteccion contra un archivo incompleto/viejo: no marcar "cancelada" a media agenda por error.
    encontradas = sum(1 for ot in ots if ot in estado_fresco)
    if encontradas * 2 < len(ots) and not a.forzar:
        print(f"ERROR: el archivo solo trae {encontradas} de las {len(ots)} OT de la agenda del {fecha} "
              f"(¿version vieja o incompleta?). No se modifico nada. Usa --forzar si es correcto.", file=sys.stderr)
        return 2

    # ---- 1) estados
    estados_todos = cargar_json(estados_path, {})
    estados_todos[fecha] = {ot: estado_fresco.get(ot, "cancelada") for ot in ots}
    guardar_json(estados_path, estados_todos)
    print(f"OK -> {estados_path.name} actualizado ({len(estados_todos[fecha])} OT del {fecha}).")

    # ---- 2) ET
    esp_todos = cargar_json(especialistas_path, {})
    esp_todos[fecha] = {ot: et_fresco[ot] for ot in ots if ot in et_fresco}
    guardar_json(especialistas_path, esp_todos)
    print(f"OK -> {especialistas_path.name} actualizado ({len(esp_todos[fecha])} OT con especialista).")

    # ---- 3) ordenes nuevas (sin auditor; no se autoasignan)
    nuevas = [
        act for act in construir_actividades(df)
        if act.get("ot") and act["ot"] not in info_actividad
        and estado_fresco.get(act["ot"], "cancelada") not in ESTADOS_INVALIDOS
    ]
    nuevas_todos = cargar_json(nuevas_path, {})
    nuevas_todos[fecha] = nuevas
    guardar_json(nuevas_path, nuevas_todos)
    if nuevas:
        print(f"OK -> {nuevas_path.name} actualizado ({len(nuevas)} orden(es) nueva(s): {', '.join(x['ot'] for x in nuevas)}).")
    else:
        print(f"OK -> {nuevas_path.name} actualizado (0 ordenes nuevas).")

    # ---- 4) solo informativo: asignadas que se cayeron (no se reasigna nada)
    overrides = (cargar_json(reasign_path, {}) or {}).get(fecha, {})
    caidas = []
    for ot, act in info_actividad.items():
        auditor = overrides[ot] if ot in overrides else act.get("auditor")
        if auditor and estado_fresco.get(ot, "cancelada") in ESTADOS_INVALIDOS:
            caidas.append((ot, act.get("nombre"), auditor, estado_fresco.get(ot, "no aparece en el archivo")))
    hora = ahora.strftime("%H:%M")
    if not caidas:
        print(f"OK -- {fecha} {hora}: ordenes al dia. Ninguna actividad asignada aparecio cancelada, suspendida o reprogramada.")
    else:
        print(f"OK -- {fecha} {hora}: ordenes al dia. {len(caidas)} actividad(es) asignada(s) caida(s), NO se reasignan "
              f"(se activa el backup desde el dashboard):")
        for ot, nombre, auditor, est in sorted(caidas):
            print(f"  - OT {ot} ({nombre}), asignada a {auditor}: {est}.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
