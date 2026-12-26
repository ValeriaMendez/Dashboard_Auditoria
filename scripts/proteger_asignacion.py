#!/usr/bin/env python3
"""
proteger_asignacion.py
----------------------
Candado de las asignaciones manuales (Valeria, 20/10/2026: "quiero que me asegures que
no se realizan cambios en las asignaciones luego de lo que yo haga cambios manualmente").

Corre en daily.yml justo DESPUES de generar el nuevo dashboard/data/latest.json y ANTES de
subirlo al repo. Compara contra lo que ya esta publicado en el repo (origen) y decide:

  * Si la fecha del nuevo latest.json YA tiene cambios manuales guardados en
    reasignaciones.json  ->  se descarta la asignacion nueva y se deja el latest.json
    publicado tal cual (nada cambia para nadie). Queda anotado en el registro.
  * Si no hay cambios manuales  ->  se deja pasar la asignacion nueva y se anota en el
    registro que se genero / que ordenes cambiaron de auditor respecto a la anterior.
  * Con --forzar (input "forzar" del workflow) se deja pasar siempre, anotandolo.

El registro (dashboard/data/log_motor.json) lo escribe SOLO este script (GitHub Actions).
Los cambios manuales los registra el servidor dentro de reasignaciones.json (clave "_log").
Este script NUNCA modifica reasignaciones.json.

Uso:
    python scripts/proteger_asignacion.py --previo /tmp/latest_publicado.json \
        --reasignaciones /tmp/reasignaciones_publicadas.json \
        --nuevo dashboard/data/latest.json --log dashboard/data/log_motor.json [--forzar]
"""
from __future__ import annotations

import argparse
import json
import shutil
from datetime import datetime, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

MAX_EVENTOS = 3000
DIAS_GUARDAR = 90


def _cargar(ruta, defecto):
    try:
        return json.loads(Path(ruta).read_text(encoding="utf-8"))
    except Exception:
        return defecto


def _ahora() -> str:
    return datetime.now(ZoneInfo("America/Lima")).isoformat(timespec="seconds")


def _por_ot(latest: dict) -> dict:
    return {str(a.get("ot", "")).strip(): a for a in (latest or {}).get("actividades", []) if a.get("ot")}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--previo", required=True, help="latest.json publicado en el repo (antes de esta corrida)")
    ap.add_argument("--reasignaciones", required=True, help="reasignaciones.json publicado en el repo (lo mas fresco)")
    ap.add_argument("--nuevo", required=True, help="latest.json recien generado (se puede reemplazar)")
    ap.add_argument("--log", required=True, help="dashboard/data/log_motor.json")
    ap.add_argument("--forzar", action="store_true")
    args = ap.parse_args()

    nuevo = _cargar(args.nuevo, None)
    if not nuevo or not nuevo.get("fecha"):
        print("proteger_asignacion: no hay latest.json nuevo; no hay nada que revisar.")
        return
    fecha = nuevo["fecha"]
    previo = _cargar(args.previo, None)
    reasig = _cargar(args.reasignaciones, {})
    manuales = {k: v for k, v in (reasig.get(fecha) or {}).items()} if isinstance(reasig, dict) else {}

    if previo and previo == nuevo:
        print("proteger_asignacion: la asignacion no cambio respecto a lo publicado; no se anota nada.")
        return
    p, n = _por_ot(previo) if previo and previo.get("fecha") == fecha else {}, _por_ot(nuevo)
    # Cambios de auditor que traeria la asignacion nueva respecto a la ya publicada (misma fecha).
    difs = []
    for ot, a in n.items():
        antes = (p.get(ot) or {}).get("auditor") if ot in p else None
        despues = a.get("auditor") or None
        if p and ot in p and (antes or None) != despues:
            difs.append((ot, a, antes or None, despues))
    eventos = []
    ts = _ahora()

    def ev(**kw):
        base = {"ts": ts, "fecha": fecha, "origen": "motor", "usuario": "Proceso automático"}
        base.update(kw)
        eventos.append(base)

    if manuales and p and not args.forzar:
        # Candado: se conserva exactamente lo publicado.
        shutil.copyfile(args.previo, args.nuevo)
        ev(tipo="omitida", ot="", cliente="", turno="", antes=None, despues=None,
           detalle=f"Corrida omitida: la agenda del {fecha} ya tiene {len(manuales)} cambio(s) manual(es). "
                   f"Se dejó la asignación publicada sin tocar"
                   + (f" (la nueva habría cambiado {len(difs)} orden(es))." if difs else "."))
        print(f"CANDADO: {fecha} tiene {len(manuales)} cambios manuales -> se conserva la asignacion publicada.")
    elif p:
        for ot, a, antes, despues in difs:
            ev(tipo="reasignada_por_motor", ot=ot, cliente=a.get("nombre", ""), turno=a.get("turno", ""),
               antes=antes, despues=despues,
               detalle="Regenerada a pedido de un usuario (confirmó descartar sus cambios manuales)" if args.forzar else "Nueva corrida del proceso")
        if not difs:
            ev(tipo="regenerada", ot="", cliente="", turno="", antes=None, despues=None,
               detalle="Nueva corrida del proceso: sin cambios de auditor.")
        print(f"Asignacion regenerada para {fecha}: {len(difs)} orden(es) con otro auditor.")
    else:
        asig = sum(1 for a in n.values() if a.get("auditor"))
        ev(tipo="generada", ot="", cliente="", turno="", antes=None, despues=None,
           detalle=f"Asignación generada por el proceso: {asig} de {len(n)} actividades con auditor.")
        print(f"Asignacion generada para {fecha}: {asig}/{len(n)}.")

    log = _cargar(args.log, {"eventos": []})
    lista = (log.get("eventos") if isinstance(log, dict) else None) or []
    corte = (datetime.now(ZoneInfo("America/Lima")) - timedelta(days=DIAS_GUARDAR)).isoformat()
    lista = [e for e in lista if str(e.get("ts", "")) >= corte] + eventos
    Path(args.log).parent.mkdir(parents=True, exist_ok=True)
    Path(args.log).write_text(json.dumps({"eventos": lista[-MAX_EVENTOS:]}, ensure_ascii=False, indent=1), encoding="utf-8")


if __name__ == "__main__":
    main()
