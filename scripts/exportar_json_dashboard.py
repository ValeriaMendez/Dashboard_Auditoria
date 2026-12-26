#!/usr/bin/env python3
"""
exportar_json_dashboard.py
---------------------------
Convierte el Excel de asignación del día (salida de assign_auditors.py, formato
"reducido" + columna Auditor) al mismo formato JSON que usa el array ACTIVIDADES
embebido en dashboard/index.html: {nombre, direccion, turno, ot, producto,
distrito, auditor, lat, lon, especialista, grupo, estado}.

Pensado para correr como último paso de run_daily.py, dejando el resultado en
dashboard/data/latest.json -- ese archivo es el que un paso siguiente de
daily.yml sube (commit) al repo, y el que la automatización del link de
Artifact (tarea programada de Claude) lee vía la API de GitHub para republicar
el dashboard con los datos del día sin intervención manual.

Incluye el mismo chequeo defensivo de lat/lon invertidas que ya usa el JS del
dashboard: si las coordenadas caen fuera del rango esperado de Perú pero
invertirlas las deja dentro de rango, se invierten.

Uso:
    python scripts/exportar_json_dashboard.py \
        --entrada data/output/asignacion_2026-09-07.xlsx \
        --fecha 2026-09-07 \
        --salida dashboard/data/latest.json
"""
from __future__ import annotations

import argparse
import json
from pathlib import Path

import sys

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent))
from normalizar_nombres import canon_distrito, canon_nombre_et  # noqa: E402

# Bounding box aproximado de Perú.
LAT_MIN, LAT_MAX = -18.5, 0.5
LON_MIN, LON_MAX = -82.0, -68.0


def _dentro_de_peru(lat: float, lon: float) -> bool:
    return LAT_MIN <= lat <= LAT_MAX and LON_MIN <= lon <= LON_MAX


def _corregir_lat_lon(lat: float, lon: float) -> tuple[float, float]:
    if _dentro_de_peru(lat, lon):
        return lat, lon
    if _dentro_de_peru(lon, lat):
        return lon, lat
    return lat, lon


def _turno(intervalo: str) -> str | None:
    s = str(intervalo).strip().upper()
    if s.startswith("AM"):
        return "AM"
    if s.startswith("PM"):
        return "PM"
    return None


def _texto(valor, default: str = "") -> str:
    if pd.isna(valor):
        return default
    return str(valor).strip()


def construir_actividades(df: pd.DataFrame) -> list[dict]:
    actividades = []
    for _, row in df.iterrows():
        coords = str(row.get("Coordenadas", ""))
        lat = lon = None
        if "," in coords:
            try:
                lat_str, lon_str = coords.split(",", 1)
                lat, lon = float(lat_str.strip()), float(lon_str.strip())
                lat, lon = _corregir_lat_lon(lat, lon)
                lat, lon = round(lat, 5), round(lon, 5)
            except ValueError:
                lat = lon = None

        auditor = _texto(row.get("Auditor"))
        estado = _texto(row.get("Estado de actividad")).lower()
        actividades.append({
            "nombre": _texto(row.get("Nombre")),
            "direccion": _texto(row.get("Dirección")),
            "turno": _turno(row.get("Intervalo de tiempo")),
            "ot": _texto(row.get("Orden de trabajo")),
            "producto": _texto(row.get("Producto/Plan contratado")),
            "distrito": canon_distrito(_texto(row.get("Distrito"))),
            "auditor": auditor or None,
            "lat": lat,
            "lon": lon,
            "especialista": canon_nombre_et(_texto(row.get("Especialista Técnico"))),
            "grupo": _texto(row.get("Grupo")),
            "criterio_supervision": _texto(row.get("Criterio supervisión")) or None,
            # "Estado de actividad" tal como lo vio assign_auditors.py la noche
            # anterior (ej. "pendiente", "cancelada") -- Valeria, 17/09/2026:
            # quiere verlo en el dashboard. scraper/verificar_cortes.py lo
            # refresca durante el día en dashboard/data/estados.json (el
            # corte de 8:30am/12pm sabe el estado más nuevo para las OT que
            # ya cambiaron); esto de acá es solo el punto de partida.
            "estado": estado or None,
            # Backup (2.ª prioridad) que dejó assign_auditors.py para esta actividad
            # (Valeria, 20/10/2026). Solo viene en las actividades asignadas a un auditor.
            "backup_ot": (_texto(row.get("Backup OT")).removesuffix(".0")) or None,
            "backup_motivo": _texto(row.get("Backup motivo")) or None,
        })
    return actividades


def guardar_historial(ruta: Path, fecha: str, actividades: list[dict]) -> None:
    """Deja en dashboard/data/resumen_dia.json lo que el motor asignó para `fecha`
    (Valeria, 03/11/2026, pestaña "Resumen del día"): programadas por turno, por
    auditor y OT -> turno. Es lo único que se pisa en cada corrida: el comentario
    del día y las cifras manuales que escribe el dashboard NO se tocan."""
    try:
        datos = json.loads(ruta.read_text(encoding="utf-8")) if ruta.exists() else {}
    except Exception:
        datos = {}
    dias = datos.setdefault("dias", {})
    dia = dias.setdefault(fecha, {})
    prog = {"AM": 0, "PM": 0}
    por_aud: dict[str, dict] = {}
    ots: dict[str, str] = {}
    for a in actividades:
        if not a.get("auditor") or a.get("turno") not in prog:
            continue
        prog[a["turno"]] += 1
        por_aud.setdefault(a["auditor"], {"AM": 0, "PM": 0})[a["turno"]] += 1
        if a.get("ot"):
            ots[str(a["ot"]).removesuffix(".0")] = a["turno"]
    dia["prog"], dia["auditores"], dia["ots"] = prog, por_aud, ots
    ruta.parent.mkdir(parents=True, exist_ok=True)
    ruta.write_text(json.dumps(datos, ensure_ascii=False, indent=1), encoding="utf-8")


def main():
    ap = argparse.ArgumentParser(description="Exporta la asignación del día al JSON que lee el dashboard.")
    ap.add_argument("--entrada", required=True, help="Excel de asignación (salida de assign_auditors.py)")
    ap.add_argument("--fecha", required=True, help="Fecha de la asignación, formato YYYY-MM-DD")
    ap.add_argument("--salida", required=True, help="Ruta del JSON de salida (ej. dashboard/data/latest.json)")
    ap.add_argument("--historial", default="", help="JSON acumulado por día (dashboard/data/resumen_dia.json); opcional")
    args = ap.parse_args()

    df = pd.read_excel(args.entrada, sheet_name="Actividades", engine="openpyxl")
    actividades = construir_actividades(df)

    salida = Path(args.salida)
    salida.parent.mkdir(parents=True, exist_ok=True)
    with open(salida, "w", encoding="utf-8") as f:
        json.dump({"fecha": args.fecha, "actividades": actividades}, f, ensure_ascii=False, indent=2)

    if args.historial:
        guardar_historial(Path(args.historial), args.fecha, actividades)

    asignadas = sum(1 for a in actividades if a["auditor"])
    print(f"OK -> {salida} ({len(actividades)} actividades, {asignadas} asignadas, fecha {args.fecha})")


if __name__ == "__main__":
    main()
