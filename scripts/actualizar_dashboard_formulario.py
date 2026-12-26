#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
actualizar_dashboard_formulario.py
------------------------------------
Automatiza, en un solo paso, lo que hasta el 14/09/2026 se hacia a mano cada
vez que Valeria queria alinear el dashboard con su Formulario Auditoria.xlsx
mas reciente:

  1) Corre build_dashboard_data.py sobre el Formulario (junta las hojas
     "Data"/"Data1", calcula cumplimiento, cruza tecnico via mapa_tecnicos).
  2) Reemplaza las constantes AUDITORIAS_FORMULARIO e
     INCUMPLIMIENTOS_FRECUENTES dentro de dashboard/index.html con el
     resultado del paso 1.

Pensado para correr LOCAL, en la compu de Valeria, via una tarea programada
de Windows (ver guia entregada en el chat el 14/09/2026) -- por eso NO hace
git add/commit/push (eso lo hace actualizar_formulario_diario.bat, que llama
a este script, para poder revisar el log de git por separado si algo falla).

Uso:
    python scripts/actualizar_dashboard_formulario.py --formulario "C:\\...\\Formulario Auditoria.xlsx"

Si el Formulario no cambio desde la ultima corrida, igual se reprocesa y se
sobreescribe -- no hace dano, solo es un poco de trabajo de mas. Si el
archivo no existe todavia (ej. OneDrive no ha terminado de sincronizar), el
script avisa y no toca nada (sale con codigo 0, no se considera un error
para el .bat que lo llama).
"""
from __future__ import annotations

import argparse
import json
import re
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def main() -> None:
    p = argparse.ArgumentParser()
    p.add_argument("--formulario", default=None, help="Ruta a Formulario Auditoria.xlsx (fuente vieja, hasta octubre 2026)")
    p.add_argument("--base", default=None,
                   help="Ruta a base_auditoria.xlsx (fuente nueva desde 02/11/2026: reemplaza Formulario + Base_OFSC)")
    p.add_argument("--ofsc", default=None, help="Ruta a Base_OFSC.xlsx (opcional)")
    p.add_argument("--salida", default=str(ROOT / "data" / "output" / "formulario_auditoria.json"))
    args = p.parse_args()

    if not args.base and not args.formulario:
        sys.exit("Falta --base (base_auditoria.xlsx) o --formulario (fuente vieja).")
    ruta_formulario = Path(args.base or args.formulario)
    if not ruta_formulario.exists():
        print(
            f"AVISO: no se encontro el Formulario en {ruta_formulario} -- no se toca nada "
            f"(¿OneDrive todavia sincronizando?)."
        )
        sys.exit(0)

    print(f"1/2 -- procesando {ruta_formulario.name} ...")
    if args.base:
        # Fuente nueva: solo base_auditoria.xlsx, de noviembre en adelante (lo anterior se conserva).
        cmd = [
            sys.executable, str(ROOT / "scripts" / "build_dashboard_data_base.py"),
            "--base", str(ruta_formulario),
            "--existente", args.salida,
            "--salida", args.salida,
        ]
    else:
        cmd = [
            sys.executable, str(ROOT / "scripts" / "build_dashboard_data.py"),
            "--formulario", str(ruta_formulario),
            "--salida", args.salida,
        ]
        if args.ofsc:
            cmd += ["--ofsc", args.ofsc]
    subprocess.run(cmd, check=True, cwd=str(ROOT))

    print("2/2 -- actualizando dashboard/index.html ...")
    with open(args.salida, encoding="utf-8") as f:
        datos = json.load(f)

    auditorias = datos["auditorias"]
    incumplimientos = datos["incumplimientos_frecuentes"]

    # 'let' en vez de 'const' (Claude, 17/09/2026): dashboard/index.html ahora
    # declara estas 2 variables con 'let' porque tambien se pueden
    # sobreescribir en el navegador con datos mas frescos de
    # dashboard/data/formulario_auditoria.json (ver cargarFormularioAuditoriaLive
    # en el propio index.html) -- este reemplazo sigue escribiendo 'let' para
    # no romper esa parte.
    nueva_linea_auditorias = "let AUDITORIAS_FORMULARIO = " + json.dumps(auditorias, ensure_ascii=False) + ";"
    nueva_linea_incumplimientos = "let INCUMPLIMIENTOS_FRECUENTES = " + json.dumps(incumplimientos, ensure_ascii=False) + ";"

    index_path = ROOT / "dashboard" / "index.html"
    contenido = index_path.read_text(encoding="utf-8")

    # Acepta tanto 'const' (como estaba antes del 17/09/2026) como 'let'
    # (como quedo despues), para que este script no se rompa sin importar
    # cual de las 2 este en el archivo en ese momento.
    patron_aud = re.compile(r"^(?:const|let) AUDITORIAS_FORMULARIO = \[.*\];$", re.MULTILINE)
    patron_inc = re.compile(r"^(?:const|let) INCUMPLIMIENTOS_FRECUENTES = \[.*\];$", re.MULTILINE)

    if not patron_aud.search(contenido) or not patron_inc.search(contenido):
        print(
            "ERROR: no se encontraron las constantes AUDITORIAS_FORMULARIO / "
            "INCUMPLIMIENTOS_FRECUENTES en dashboard/index.html -- no se modifico nada. "
            "Avisar a Valeria/Claude, puede que el archivo haya cambiado de estructura."
        )
        sys.exit(1)

    contenido = patron_aud.sub(lambda m: nueva_linea_auditorias, contenido, count=1)
    contenido = patron_inc.sub(lambda m: nueva_linea_incumplimientos, contenido, count=1)
    index_path.write_text(contenido, encoding="utf-8")

    print(f"OK -> dashboard/index.html actualizado con {len(auditorias)} auditorias.")


if __name__ == "__main__":
    main()
