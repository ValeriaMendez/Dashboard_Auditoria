#!/usr/bin/env python3
"""
run_daily.py
-------------
Orquesta el proceso completo del día:
  1. Descarga el export completo de OFSC (download_ofsc.py)
  2. Lo reduce a 8 columnas (reduce_export.py)
  3. Corre el motor de asignación (assign_auditors.py) con config/auditores.json
  4. Deja el resultado en data/output/asignacion_<fecha>.xlsx
  5. Exporta ese resultado a dashboard/data/latest.json (exportar_json_dashboard.py)
     -- lo lee la automatización del link de Artifact (Valeria, 07/09/2026) para
     republicar el dashboard solo, sin que nadie tenga que mandar el archivo.
     Se etiqueta con la fecha de MAÑANA (08/09/2026: la agenda que trae
     download_ofsc.py ya es la del día siguiente -- ver ese script --, así
     que el JSON debe decir esa fecha, no el día en que corrió el proceso).
  6. Actualiza data/output/mapa_tecnicos_ofsc.json (actualizar_mapa_tecnicos.py,
     07/09/2026) -- guarda la relación Orden de trabajo -> técnico de HOY en una
     base acumulada que reemplaza a Base_OFSC.xlsx sin que nadie tenga que
     mantenerla a mano (ver comentario en ese script para el detalle completo).

Pensado para ser el comando que dispara el cron job de GitHub Actions
(.github/workflows/daily.yml) a la hora de corte definida (CUTOFF_HOUR_LIMA).

Uso:
    python scraper/run_daily.py
"""
from __future__ import annotations

import os
import subprocess
import sys
from datetime import datetime, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

from dotenv import load_dotenv

load_dotenv()

ROOT = Path(__file__).resolve().parent.parent


def run(cmd: list[str]) -> None:
    print(f"$ {' '.join(cmd)}")
    subprocess.run(cmd, check=True)


def main():
    hoy = datetime.now(ZoneInfo("America/Lima")).strftime("%Y-%m-%d")
    # download_ofsc.py entra a OFSC y saca la agenda de MAÑANA, no la de hoy
    # (así los auditores ya saben qué les toca antes de llegar al día
    # siguiente -- ver comentario de esa fecha en scraper/download_ofsc.py).
    # El JSON del dashboard (dashboard/data/latest.json) debe quedar
    # etiquetado con esa misma fecha -- la de las auditorías que trae adentro
    # -- no con la fecha en que corrió el proceso, para que el encabezado del
    # dashboard ("Equipo NAZCA HOGAR · <fecha>") no diga un día atrás del que
    # en realidad muestra (hallazgo de Valeria, 08/09/2026).
    # DIAS_ADELANTE (01/10/2026): por defecto 1 (agenda de MAÑANA, el uso normal).
    # Con 0 saca la agenda de HOY -- sirve para recuperar el dia cuando la corrida
    # de la tarde anterior fallo (workflow_dispatch en daily.yml, campo "dias_adelante").
    dias_adelante = int(os.environ.get("DIAS_ADELANTE", "1") or "1")
    manana = (datetime.now(ZoneInfo("America/Lima")) + timedelta(days=dias_adelante)).strftime("%Y-%m-%d")
    out_dir = ROOT / "data" / "output"
    out_dir.mkdir(parents=True, exist_ok=True)

    export_completo = out_dir / f"export_completo_{hoy}.xlsx"
    reducido = out_dir / f"reducido_{hoy}.xlsx"
    asignacion = out_dir / f"asignacion_{hoy}.xlsx"

    if os.environ.get("FUENTE_AGENDA") == "sharepoint":
        run([sys.executable, str(ROOT / "scripts" / "leer_base_sharepoint.py"),
             "--fecha", manana, "--salida", str(reducido)])
    else:
        run([sys.executable, str(ROOT / "scraper" / "download_ofsc.py"), "--salida", str(export_completo),
             "--dias-adelante", str(dias_adelante)])
        run([sys.executable, str(ROOT / "scripts" / "reduce_export.py"),
             "--entrada", str(export_completo), "--salida", str(reducido)])
    run([sys.executable, str(ROOT / "scripts" / "assign_auditors.py"),
         "--entrada", str(reducido),
         "--auditores", str(ROOT / "config" / "auditores.json"),
         "--salida", str(asignacion),
         "--fecha", manana])

    latest_json = ROOT / "dashboard" / "data" / "latest.json"
    run([sys.executable, str(ROOT / "scripts" / "exportar_json_dashboard.py"),
         "--entrada", str(asignacion),
         "--fecha", manana,
         "--salida", str(latest_json),
         "--historial", str(ROOT / "dashboard" / "data" / "resumen_dia.json")])

    # Este mapa sí se etiqueta con "hoy" -- registra el día en que el
    # scraper OBSERVÓ esa relación Orden de trabajo -> técnico (útil como
    # historial), no el día de la auditoría en sí.
    mapa_tecnicos = out_dir / "mapa_tecnicos_ofsc.json"
    run([sys.executable, str(ROOT / "scripts" / "actualizar_mapa_tecnicos.py"),
         "--entrada", str(reducido),
         "--fecha", hoy,
         "--mapa", str(mapa_tecnicos)])

    print(f"\nListo el día {hoy} (agenda para {manana}): {asignacion}")
    print(f"JSON para el dashboard: {latest_json}")
    print(f"Mapa de técnicos acumulado: {mapa_tecnicos}")


if __name__ == "__main__":
    main()
