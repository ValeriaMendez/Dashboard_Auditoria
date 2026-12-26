#!/usr/bin/env python3
"""
verificar_cortes.py
--------------------
Corte intermedio (pedido de Valeria, 10/09/2026): "necesito que tenga un
corte AM y uno a medio día en la que actualice en caso encuentre alguna
orden asignada o reasignada que esté cancelada o suspendida".

A diferencia de run_daily.py (que arma la agenda de MAÑANA una sola vez, la
tarde anterior), este script corre 2 veces más durante el propio día de la
auditoría -- 8:30am y 12:00pm hora de Lima, ver
.github/workflows/verificar_cortes.yml -- para ACTUALIZAR ESTADOS: vuelve a leer
OFSC y deja el estado y el ET (Especialista Técnico) más frescos de cada OT.
CAMBIO (Valeria, 20/10/2026): estos cortes YA NO recalculan ni reasignan nada.
Si una actividad asignada se cae (cancelada, suspendida o reprogramada), solo
queda marcada con su estado; la asignación se mantiene tal como la dejó el
motor de las 18:05 (que también deja el backup de cada auditoría de inspector)
y el dashboard permite activar ese backup a mano. Tampoco se toca
dashboard/data/reasignaciones.json.

Cómo decide qué es "hoy": la fecha de Lima en el momento en que corre.
Descarga el export de OFSC para HOY (--dias-adelante 0 de download_ofsc.py,
no "mañana" como en el uso normal) y lo compara contra
dashboard/data/latest.json + dashboard/data/reasignaciones.json, que a esa
hora ya deberían tener la agenda de HOY (armada la tarde anterior por
run_daily.py). Si dashboard/data/latest.json no trae la fecha de hoy (ej. el
proceso de la tarde anterior falló, o todavía no corrió por algún motivo),
no hay nada que verificar todavía y el script no toca nada.

El workflow de GitHub Actions es quien sube (commit) al repo lo que este script
genera, después de correrlo (igual que ya hace con dashboard/data/latest.json
en daily.yml).

Este script deja el estado más fresco de
CADA OT de hoy (no solo las caídas) en dashboard/data/estados.json --
{fecha: {ot: estado}} -- que el dashboard combina con el "estado" que ya
trae dashboard/data/latest.json desde la noche anterior (Valeria,
17/09/2026: "necesito que el estado de la orden se vea al menos en la
sección de asignaciones... deberiamos quitar esas ordenes tambien de la
parte inferior de la tabla para no reasignar a alguna cancelada"). Así, una
OT que se cae recién a media mañana no tiene que esperar hasta la
madrugada siguiente para que el dashboard sepa que ya no sirve.

Dos cosas más que hace este script (Valeria, 24/09/2026: "necesito que
cuando actualizar info de ofsc, me jale nuevas ordenes en caso existan y
que ademas, cuando actualiza el estado, tambien actualice el ET en caso
este"):

  1. Órdenes NUEVAS: si el export de OFSC de HOY trae alguna Orden de
     trabajo que NO estaba en la agenda armada la tarde anterior (no está en
     dashboard/data/latest.json), se guarda en
     dashboard/data/nuevas_ordenes.json -- {fecha: [actividad, ...]}, mismo
     formato de actividad que exportar_json_dashboard.py -- para que el
     dashboard la agregue al pool de "hoy" SIN auditor asignado (no se
     autoasigna sola, a diferencia de una caída -- Valeria solo pidió que
     "la jale", no que decida por quién le toca).
  2. ET (Especialista Técnico) más fresco: junto con el estado, este script
     también relee qué técnico tiene OFSC asignado a cada OT de hoy AHORA
     MISMO (columna "Especialista Técnico" del mismo export/reducido) y lo
     guarda en dashboard/data/especialistas.json -- {fecha: {ot:
     especialista}} -- por si OFSC reasignó al técnico durante el día
     después de armada la agenda. De paso, también actualiza con este mismo
     dato la base acumulada data/output/mapa_tecnicos_ofsc.json (llamando a
     scripts/actualizar_mapa_tecnicos.py, igual que hace run_daily.py todas
     las noches) para que ese cambio de técnico no espere hasta el proceso
     de la noche.

Uso:
    python scraper/verificar_cortes.py
"""
from __future__ import annotations

import json
import math
import subprocess
import sys
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent))
from download_ofsc import descargar  # noqa: E402

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))
from exportar_json_dashboard import construir_actividades  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
LIMA_TZ = ZoneInfo("America/Lima")

ESTADOS_INVALIDOS = {"cancelada", "suspendida", "reprogramada"}


def haversine_km(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    r = 6371.0088
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dphi = math.radians(lat2 - lat1)
    dlambda = math.radians(lon2 - lon1)
    a = math.sin(dphi / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dlambda / 2) ** 2
    return 2 * r * math.asin(math.sqrt(a))


def cargar_json(path: Path, default):
    if not path.exists():
        return default
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return default


def refrescar_agenda_futura(latest, fecha, dias, out_dir, hora_compacta,
                            estados_path, especialistas_path, nuevas_ordenes_path) -> None:
    """Actualiza estados.json, especialistas.json y nuevas_ordenes.json de una agenda futura.
    Las ordenes nuevas entran al pool SIN auditor; no se cambia ninguna asignacion."""
    actividades = latest.get("actividades", [])
    ots = [str(a.get("ot", "")).strip() for a in actividades if str(a.get("ot", "")).strip()]
    if not ots:
        print(f"AVISO: la agenda del {fecha} no tiene actividades -- no se hace nada.")
        return
    export_completo = out_dir / f"export_completo_corte_{fecha}_{hora_compacta}.xlsx"
    reducido = out_dir / f"reducido_corte_{fecha}_{hora_compacta}.xlsx"
    descargar(export_completo, dias_adelante=dias)
    subprocess.run(
        [sys.executable, str(ROOT / "scripts" / "reduce_export.py"),
         "--entrada", str(export_completo), "--salida", str(reducido)],
        check=True,
    )
    df = pd.read_excel(reducido, engine="openpyxl")
    estado_fresco: dict[str, str] = {}
    et_fresco: dict[str, str] = {}
    for _, row in df.iterrows():
        ot = str(row.get("Orden de trabajo", "")).strip()
        if ot:
            estado_fresco[ot] = str(row.get("Estado de actividad", "")).strip().lower()
            et = str(row.get("Especialista Técnico", "")).strip()
            if et:
                et_fresco[ot] = et
    estados_todos = cargar_json(estados_path, {})
    estados_todos[fecha] = {ot: estado_fresco.get(ot, "cancelada") for ot in ots}
    estados_path.write_text(json.dumps(estados_todos, ensure_ascii=False, indent=2), encoding="utf-8")
    esp_todos = cargar_json(especialistas_path, {})
    esp_todos[fecha] = {ot: et_fresco[ot] for ot in ots if ot in et_fresco}
    especialistas_path.write_text(json.dumps(esp_todos, ensure_ascii=False, indent=2), encoding="utf-8")
    # Ordenes nuevas de esa fecha (Valeria, 22/10/2026): las que trae OFSC y no estaban en la agenda.
    actividades_frescas = construir_actividades(df)
    nuevas = [
        act for act in actividades_frescas
        if act.get("ot") and act["ot"] not in set(ots)
        and estado_fresco.get(act["ot"], "cancelada") not in ESTADOS_INVALIDOS
    ]
    nuevas_todos = cargar_json(nuevas_ordenes_path, {})
    nuevas_todos[fecha] = nuevas
    nuevas_ordenes_path.write_text(json.dumps(nuevas_todos, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"OK -- agenda futura {fecha}: {len(ots)} OT, estados y {len(esp_todos[fecha])} ET actualizados, "
          f"{len(nuevas)} orden(es) nueva(s) al pool.")


def main() -> None:
    ahora = datetime.now(LIMA_TZ)
    hoy = ahora.strftime("%Y-%m-%d")
    hora_compacta = ahora.strftime("%H%M")

    out_dir = ROOT / "data" / "output"
    out_dir.mkdir(parents=True, exist_ok=True)

    latest_path = ROOT / "dashboard" / "data" / "latest.json"
    reasign_path = ROOT / "dashboard" / "data" / "reasignaciones.json"
    estados_path = ROOT / "dashboard" / "data" / "estados.json"
    especialistas_path = ROOT / "dashboard" / "data" / "especialistas.json"
    nuevas_ordenes_path = ROOT / "dashboard" / "data" / "nuevas_ordenes.json"

    latest = cargar_json(latest_path, None)

    # Agenda de un DIA POSTERIOR (ej. la de mañana, armada a las 18:05): no hay
    # caidas que reasignar todavia, pero si se puede refrescar el estado y el
    # ET (Especialista Tecnico) de cada OT con el export de ese dia, para que
    # el boton "Actualizar informacion de OFSC" tambien funcione ahi.
    fecha_latest = latest.get("fecha") if latest else None
    if latest and fecha_latest and fecha_latest > hoy:
        dias = (datetime.strptime(fecha_latest, "%Y-%m-%d").date() - ahora.date()).days
        if 0 < dias <= 7:
            refrescar_agenda_futura(latest, fecha_latest, dias, out_dir, hora_compacta,
                                    estados_path, especialistas_path, nuevas_ordenes_path)
            return

    if not latest or latest.get("fecha") != hoy:
        print(
            f"AVISO: dashboard/data/latest.json no tiene la agenda de hoy ({hoy}) "
            f"-- tiene fecha {latest.get('fecha') if latest else 'ninguna'!r}. "
            f"No hay nada que verificar todavía, no se hace nada."
        )
        return

    actividades = latest.get("actividades", [])
    if not actividades:
        print("AVISO: la agenda de hoy no tiene ninguna actividad -- no hay nada que verificar.")
        return

    reasignaciones = cargar_json(reasign_path, {})
    overrides_hoy = reasignaciones.get(hoy, {})

    # Estado actual de cada OT (asignada o reasignada) tal como lo ve el
    # dashboard AHORA MISMO: el override manda si existe (incluido null =
    # se quitó a mano), si no el auditor que le puso el motor anoche.
    estado_actual: dict[str, str | None] = {}
    info_actividad: dict[str, dict] = {}
    for a in actividades:
        ot = str(a.get("ot", "")).strip()
        if not ot:
            continue
        auditor = overrides_hoy[ot] if ot in overrides_hoy else a.get("auditor")
        estado_actual[ot] = auditor or None
        info_actividad[ot] = a

    # Descarga el export de HOY (no "mañana") y lo reduce con el mismo
    # pipeline/filtros de siempre, para saber el estado REAL en OFSC de cada
    # OT en este momento.
    export_completo = out_dir / f"export_completo_corte_{hoy}_{hora_compacta}.xlsx"
    reducido = out_dir / f"reducido_corte_{hoy}_{hora_compacta}.xlsx"

    descargar(export_completo, dias_adelante=0)
    subprocess.run(
        [
            sys.executable, str(ROOT / "scripts" / "reduce_export.py"),
            "--entrada", str(export_completo),
            "--salida", str(reducido),
        ],
        check=True,
    )

    df = pd.read_excel(reducido, engine="openpyxl")
    estado_fresco: dict[str, str] = {}
    et_fresco: dict[str, str] = {}
    for _, row in df.iterrows():
        ot = str(row.get("Orden de trabajo", "")).strip()
        if ot:
            estado_fresco[ot] = str(row.get("Estado de actividad", "")).strip().lower()
            especialista_row = str(row.get("Especialista Técnico", "")).strip()
            if especialista_row:
                et_fresco[ot] = especialista_row

    # Deja el estado más fresco de CADA OT de hoy (no solo las caídas) en
    # dashboard/data/estados.json, sin importar si este corte encontró algo
    # caído o no -- así el dashboard siempre puede mostrar el último estado
    # conocido y sacar del "pool sin asignar" a las que ya no sirven (Valeria,
    # 17/09/2026, ver docstring arriba). Si una OT de hoy ya no aparece en el
    # export (se trata como "cancelada", mismo criterio que usan las
    # "caídas" más abajo).
    estados_todos = cargar_json(estados_path, {})
    estados_todos[hoy] = {ot: estado_fresco.get(ot, "cancelada") for ot in info_actividad}
    estados_path.parent.mkdir(parents=True, exist_ok=True)
    estados_path.write_text(json.dumps(estados_todos, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"OK -> {estados_path} actualizado ({len(estados_todos[hoy])} OT de hoy).")

    # ET (Especialista Técnico) más fresco de cada OT de hoy (Valeria,
    # 24/09/2026) -- mismo criterio que estados.json de arriba, pero con el
    # técnico que OFSC tiene asignado a esa OT ahora mismo, por si cambió
    # durante el día. Solo se guardan las OT donde el export de hoy sí trae
    # un especialista (si viene vacío no se sobreescribe nada -- se deja que
    # el dashboard siga mostrando el que ya tenía).
    especialistas_todos = cargar_json(especialistas_path, {})
    especialistas_todos[hoy] = {ot: et_fresco[ot] for ot in info_actividad if ot in et_fresco}
    especialistas_path.parent.mkdir(parents=True, exist_ok=True)
    especialistas_path.write_text(json.dumps(especialistas_todos, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"OK -> {especialistas_path} actualizado ({len(especialistas_todos[hoy])} OT con especialista).")

    # Órdenes NUEVAS: OT que trae el export de HOY pero que no estaban en la
    # agenda armada la tarde anterior (Valeria, 24/09/2026: "que me jale
    # nuevas ordenes en caso existan"). Se guardan completas (mismo formato
    # de actividad que usa el dashboard) para que se agreguen al pool de hoy
    # SIN auditor -- no se autoasignan solas, a diferencia de una caída.
    # Se descartan las que ya vienen canceladas/suspendidas/reprogramadas: no
    # tiene sentido "jalar" una orden nueva que ya nació muerta.
    actividades_frescas = construir_actividades(df)
    nuevas = [
        act for act in actividades_frescas
        if act.get("ot") and act["ot"] not in info_actividad
        and estado_fresco.get(act["ot"], "cancelada") not in ESTADOS_INVALIDOS
    ]
    nuevas_todos = cargar_json(nuevas_ordenes_path, {})
    nuevas_todos[hoy] = nuevas
    nuevas_ordenes_path.parent.mkdir(parents=True, exist_ok=True)
    nuevas_ordenes_path.write_text(json.dumps(nuevas_todos, ensure_ascii=False, indent=2), encoding="utf-8")
    if nuevas:
        print(f"OK -> {nuevas_ordenes_path} actualizado ({len(nuevas)} orden(es) nueva(s) hoy: "
              f"{', '.join(a['ot'] for a in nuevas)}).")
    else:
        print(f"OK -> {nuevas_ordenes_path} actualizado (0 órdenes nuevas hoy).")

    # De paso, deja esta misma lectura de ET en la base acumulada
    # data/output/mapa_tecnicos_ofsc.json (lo mismo que hace run_daily.py
    # todas las noches, ver scripts/actualizar_mapa_tecnicos.py) para que un
    # cambio de técnico detectado a media mañana no tenga que esperar hasta
    # el proceso nocturno. No es crítico para este corte -- si falla, se
    # avisa pero no se corta el resto del script.
    try:
        mapa_tecnicos = out_dir / "mapa_tecnicos_ofsc.json"
        subprocess.run(
            [
                sys.executable, str(ROOT / "scripts" / "actualizar_mapa_tecnicos.py"),
                "--entrada", str(reducido),
                "--fecha", hoy,
                "--mapa", str(mapa_tecnicos),
            ],
            check=True,
        )
    except Exception as exc:
        print(f"AVISO: no se pudo actualizar {out_dir / 'mapa_tecnicos_ofsc.json'} en este corte: {exc}")

    # Solo informativo (no se reasigna nada, ver docstring): lista las OT que ya tienen
    # auditor y cuyo estado fresco es cancelada/suspendida/reprogramada, o que ya ni
    # aparecen en el export de hoy.
    caidas = sorted(
        ot for ot, auditor in estado_actual.items()
        if auditor and estado_fresco.get(ot, "cancelada") in ESTADOS_INVALIDOS
    )
    if not caidas:
        print(f"OK -- corte {hoy} {ahora.strftime('%H:%M')}: estados al día. Ninguna actividad asignada apareció cancelada, suspendida o reprogramada.")
    else:
        print(f"OK -- corte {hoy} {ahora.strftime('%H:%M')}: estados al día. {len(caidas)} actividad(es) asignada(s) caída(s), NO se reasignan (se activa el backup desde el dashboard):")
        for ot in caidas:
            print(f"  - OT {ot} ({info_actividad[ot].get('nombre')}), asignada a {estado_actual[ot]}: {estado_fresco.get(ot, 'no encontrada en el export de hoy')}.")


if __name__ == "__main__":
    main()
