#!/usr/bin/env python3
"""Actualiza los JSON del dashboard desde base_auditoria.xlsx en SharePoint.

No modifica la agenda, estados OFSC ni reasignaciones. Descarga el Excel con
Microsoft Graph y reutiliza build_dashboard_data_base.py para generar:
  - data/output/formulario_auditoria.json
  - dashboard/data/formulario_auditoria.json
"""
from __future__ import annotations

import argparse
import os
import subprocess
import sys
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))

import leer_base_sharepoint as lb  # noqa: E402

LIMA = ZoneInfo("America/Lima")


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Actualiza la data de auditorías desde SharePoint.")
    ap.add_argument("--archivo", help="copia local de base_auditoria.xlsx")
    ap.add_argument("--url", default=os.environ.get("BASE_AUDITORIA_URL"), help="enlace SharePoint")
    ap.add_argument("--copia-local", default=str(ROOT / "data" / "input" / "base_auditoria.xlsx"))
    ap.add_argument("--desde", default="2026-11-01", help="primer día que se reemplaza desde la base")
    ap.add_argument("--max-antiguedad-min", type=int, default=0,
                    help="0 = no bloquear por antigüedad; la base solo cambia cuando hay auditorías")
    ap.add_argument("--esperar-min", type=int, default=0)
    args = ap.parse_args(argv)

    try:
        ruta, mod, origen, antig = lb.obtener_archivo(args)
    except lb.ErrorFuente as exc:
        print(f"ERROR: {exc} No se modificó ningún JSON.", file=sys.stderr)
        return 2

    mod_txt = mod.astimezone(LIMA).strftime("%d/%m/%Y %H:%M") if mod else "desconocida"
    print(f"[base_auditoria] Origen: {origen} | última modificación: {mod_txt} hora Lima")

    salida = ROOT / "data" / "output" / "formulario_auditoria.json"
    salida_dashboard = ROOT / "dashboard" / "data" / "formulario_auditoria.json"
    cmd = [
        sys.executable,
        str(ROOT / "scripts" / "build_dashboard_data_base.py"),
        "--base", str(ruta),
        "--desde", args.desde,
        "--existente", str(salida),
        "--salida", str(salida),
        "--salida-dashboard", str(salida_dashboard),
    ]
    subprocess.run(cmd, check=True, cwd=str(ROOT))
    print(f"OK -- actualización terminada {datetime.now(LIMA):%d/%m/%Y %H:%M} hora Lima.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
