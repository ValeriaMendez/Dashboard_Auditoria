#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
actualizar_mapa_tecnicos.py
----------------------------
Mantiene data/output/mapa_tecnicos_ofsc.json: un diccionario acumulado
Orden de trabajo -> tecnico instalador (y fecha en que se vio), armado
dia a dia a partir del export reducido que ya genera scraper/run_daily.py
(reducido_<fecha>.xlsx, columnas "Orden de trabajo" + "Especialista
Tecnico").

Por que existe (Valeria, 07/09/2026): el campo "Recurso" del Formulario de
Auditoria (pestana Detalle: tecnico + Grupo por auditoria) se obtenia
cruzando la OT contra Base_OFSC.xlsx -- un archivo que alguien tiene que
mantener actualizado a mano. Ese archivo dejo de cubrir setiembre y las
auditorias nuevas se quedaron sin tecnico identificado. Este script
reemplaza esa dependencia manual: como el scraper de OFSC YA corre solo
todos los dias via GitHub Actions y YA trae Orden de trabajo +
Especialista Tecnico en el export reducido, con guardar esa relacion cada
dia se arma sola, con el tiempo, una base acumulada equivalente a
Base_OFSC.xlsx pero que nunca se desactualiza -- sin que nadie tenga que
subir ni mantener nada a mano.

Se ejecuta automaticamente cada dia de semana como parte de
scraper/run_daily.py (despues de reduce_export.py), y el resultado se
commitea al repo junto con dashboard/data/latest.json (ver
.github/workflows/daily.yml).

Uso:
    python scripts/actualizar_mapa_tecnicos.py \
        --entrada data/output/reducido_2026-09-07.xlsx \
        --fecha 2026-09-07 \
        --mapa data/output/mapa_tecnicos_ofsc.json
"""
from __future__ import annotations

import argparse
import json
import os

import pandas as pd


def cargar_mapa(ruta_mapa: str) -> dict:
    if os.path.exists(ruta_mapa):
        with open(ruta_mapa, encoding="utf-8") as f:
            return json.load(f)
    return {}


def actualizar(ruta_entrada: str, fecha: str, ruta_mapa: str) -> None:
    df = pd.read_excel(ruta_entrada)
    if "Orden de trabajo" not in df.columns or "Especialista Tecnico" not in df.columns and "Especialista Técnico" not in df.columns:
        print("AVISO: el archivo de entrada no tiene 'Orden de trabajo' + 'Especialista Tecnico' -- no se actualiza el mapa.")
        return

    col_especialista = "Especialista Técnico" if "Especialista Técnico" in df.columns else "Especialista Tecnico"
    df["Orden de trabajo"] = df["Orden de trabajo"].astype(str).str.replace(".0", "", regex=False).str.strip()

    mapa = cargar_mapa(ruta_mapa)
    nuevas = 0
    actualizadas = 0

    for _, row in df.iterrows():
        ot = row.get("Orden de trabajo", "")
        especialista = row.get(col_especialista, "")
        if not ot or ot == "nan" or pd.isna(especialista) or not str(especialista).strip():
            continue
        especialista = str(especialista).strip()
        # OFSC recien asigna el tecnico real a las 6pm (aclarado por Valeria,
        # 03/09/2026) -- antes de eso el campo trae el nombre de la cola
        # ("CALIDAD_CAMPO"). run_daily.py corre a las 18:15 Lima, despues de
        # ese corte, asi que en el uso normal esto no deberia pasar -- pero
        # se descarta por las dudas para no ensuciar el mapa acumulado.
        if especialista.upper() == "CALIDAD_CAMPO":
            continue

        anterior = mapa.get(ot)
        if anterior is None:
            mapa[ot] = {"especialista": especialista, "fecha": fecha}
            nuevas += 1
        elif anterior.get("especialista") != especialista:
            # Una OT ya vista pero con otro tecnico -- se actualiza y se
            # guarda la fecha mas reciente (por si hubo una reasignacion).
            mapa[ot] = {"especialista": especialista, "fecha": fecha}
            actualizadas += 1

    os.makedirs(os.path.dirname(ruta_mapa) or ".", exist_ok=True)
    with open(ruta_mapa, "w", encoding="utf-8") as f:
        json.dump(mapa, f, ensure_ascii=False, indent=2, sort_keys=True)

    print(f"OK -> mapa_tecnicos_ofsc.json: {nuevas} OT nuevas, {actualizadas} actualizadas, {len(mapa)} en total.")
    print(f"      Guardado en {ruta_mapa}")


if __name__ == "__main__":
    p = argparse.ArgumentParser()
    p.add_argument("--entrada", required=True, help="Ruta al reducido_<fecha>.xlsx del dia")
    p.add_argument("--fecha", required=True, help="Fecha del dia procesado (YYYY-MM-DD)")
    p.add_argument("--mapa", default="data/output/mapa_tecnicos_ofsc.json")
    args = p.parse_args()
    actualizar(args.entrada, args.fecha, args.mapa)
