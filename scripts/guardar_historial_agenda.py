#!/usr/bin/env python3
"""Conserva la agenda publicada que va a ser sustituida por latest.json."""
import argparse
import json
import re
from pathlib import Path


def leer(ruta):
    try:
        return json.loads(Path(ruta).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def guardar(previo, nuevo, reasignaciones, bloques, carpeta, ets_nuevos=None, criterios_sup=None):
    if not isinstance(previo, dict) or not isinstance(nuevo, dict):
        return None
    fecha = str(previo.get("fecha") or "")
    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", fecha) or fecha == nuevo.get("fecha"):
        return None
    actividades = previo.get("actividades")
    if not isinstance(actividades, list):
        return None
    cambios = reasignaciones.get(fecha, {}) if isinstance(reasignaciones, dict) else {}
    if not isinstance(cambios, dict):
        cambios = {}
    finales = []
    for actividad in actividades:
        if not isinstance(actividad, dict):
            continue
        fila = dict(actividad)
        ot = str(fila.get("ot") or "")
        if ot in cambios:
            fila["auditor"] = cambios[ot]
        finales.append(fila)
    carpeta = Path(carpeta)
    carpeta.mkdir(parents=True, exist_ok=True)
    datos = {"fecha": fecha, "actividades": finales,
             "bloques": (bloques.get(fecha, {}) if isinstance(bloques, dict) else {}),
             "ets_nuevos": (ets_nuevos or {}).get("ets", []) if isinstance(ets_nuevos, dict) else [],
             "criterios_sup": criterios_sup if isinstance(criterios_sup, dict) else {}}
    (carpeta / f"{fecha}.json").write_text(json.dumps(datos, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")
    indice = leer(carpeta / "index.json")
    if not isinstance(indice, dict):
        indice = {}
    fechas = {f for f in indice.get("fechas", []) if isinstance(f, str) and re.fullmatch(r"\d{4}-\d{2}-\d{2}", f)}
    fechas.add(fecha)
    (carpeta / "index.json").write_text(json.dumps({"fechas": sorted(fechas)}, ensure_ascii=False, indent=2), encoding="utf-8")
    return fecha


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    for nombre in ("previo", "nuevo", "reasignaciones", "bloques", "carpeta"):
        parser.add_argument("--" + nombre, required=True)
    parser.add_argument("--ets-nuevos")
    parser.add_argument("--criterios-sup")
    a = parser.parse_args()
    fecha = guardar(leer(a.previo), leer(a.nuevo), leer(a.reasignaciones), leer(a.bloques),
                    a.carpeta, leer(a.ets_nuevos) if a.ets_nuevos else None,
                    leer(a.criterios_sup) if a.criterios_sup else None)
    print("Agenda archivada: " + fecha if fecha else "Sin cambio de fecha; no se archiva todavía.")
