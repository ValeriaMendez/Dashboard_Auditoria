#!/usr/bin/env python3
"""
Actualiza estados, especialistas y órdenes nuevas desde la base OFSC
almacenada en SharePoint.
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
    path.write_text(
        json.dumps(datos, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(
        description="Actualiza estados, ET y órdenes nuevas desde la base de SharePoint."
    )
    ap.add_argument(
        "--archivo",
        help="Copia local de base_ofsc_auditoria.xlsx; si se omite, usa SharePoint.",
    )
    ap.add_argument(
        "--url",
        help="Enlace de SharePoint o variable BASE_OFSC_URL.",
    )
    ap.add_argument(
        "--datos",
        default=str(ROOT / "dashboard" / "data"),
        help="Carpeta con latest.json, estados.json y archivos relacionados.",
    )
    ap.add_argument(
        "--copia-local",
        default=str(ROOT / "data" / "input" / "base_ofsc_auditoria.xlsx"),
    )
    ap.add_argument("--hoja", default=None)
    ap.add_argument(
        "--hoy",
        help="Fecha AAAA-MM-DD para pruebas; por defecto usa la fecha de Lima.",
    )
    ap.add_argument(
        "--max-antiguedad-min",
        type=int,
        default=120,
        help="Si el archivo es más antiguo, devuelve error 2. Use 0 para no revisar.",
    )
    ap.add_argument("--esperar-min", type=int, default=0)
    ap.add_argument(
        "--excluir-ot",
        default="",
        help="OT separadas por comas.",
    )
    ap.add_argument(
        "--forzar",
        action="store_true",
        help="Continúa aunque el archivo tenga menos de la mitad de las OT de la agenda.",
    )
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
        print(
            "AVISO: dashboard/data/latest.json no tiene agenda; "
            "no hay nada que actualizar."
        )
        return 0

    if fecha < hoy:
        print(
            f"AVISO: latest.json contiene la agenda del {fecha}, "
            f"anterior a hoy ({hoy}); no hay nada que actualizar."
        )
        return 0

    dias = (
        datetime.strptime(fecha, "%Y-%m-%d").date()
        - datetime.strptime(hoy, "%Y-%m-%d").date()
    ).days

    if dias > MAX_DIAS_ADELANTE:
        print(
            f"AVISO: la agenda de latest.json ({fecha}) está dentro de "
            f"{dias} días; no se actualiza."
        )
        return 0

    actividades = latest.get("actividades", [])
    info_actividad = {
        str(x.get("ot", "")).strip(): x
        for x in actividades
        if str(x.get("ot", "")).strip()
    }
    ots = list(info_actividad)

    if not ots:
        print(
            f"AVISO: la agenda del {fecha} no tiene actividades; "
            "no hay nada que actualizar."
        )
        return 0

    try:
        ruta, mod, origen, antig = lb.obtener_archivo(a)

        cuando = (
            f"modificado hace {int(antig.total_seconds() // 60)} min "
            f"({mod.astimezone(LIMA_TZ):%d/%m %H:%M} hora Lima)"
            if antig is not None
            else "antigüedad desconocida"
        )
        lb.log(f"Origen: {origen} | {cuando}")

        df_origen = lb.leer_hoja(ruta, a.hoja)
        df_origen.columns = [
            str(columna).strip()
            for columna in df_origen.columns
        ]

        if (
            "status_label" not in df_origen.columns
            and "estado" in df_origen.columns
        ):
            df_origen["status_label"] = df_origen["estado"]
            lb.log("Compatibilidad aplicada: estado -> status_label")

        df, r = lb.construir_reducido(
            df_origen,
            datetime.strptime(fecha, "%Y-%m-%d").date(),
            [
                x.strip()
                for x in a.excluir_ot.split(",")
                if x.strip()
            ],
        )

    except lb.ErrorFuente as e:
        print(
            f"ERROR: {e} No se modificó nada.",
            file=sys.stderr,
        )
        return 2

    lb.resumen_a_log(
        r,
        datetime.strptime(fecha, "%Y-%m-%d").date(),
    )

    if df.empty:
        print(
            f"ERROR: el archivo no contiene ninguna instalación "
            f"para {fecha}. No se modificó nada.",
            file=sys.stderr,
        )
        return 2

    estado_fresco: dict[str, str] = {}
    et_fresco: dict[str, str] = {}

    for _, row in df.iterrows():
        ot = str(row.get("Orden de trabajo", "")).strip()

        if not ot:
            continue

        estado_fresco[ot] = (
            str(row.get("Estado de actividad", ""))
            .strip()
            .lower()
        )

        especialista = str(
            row.get("Especialista Técnico", "")
        ).strip()

        if especialista:
            et_fresco[ot] = especialista

    encontradas = sum(
        1
        for ot in ots
        if ot in estado_fresco
    )

    if encontradas * 2 < len(ots) and not a.forzar:
        print(
            f"ERROR: el archivo solo contiene {encontradas} de las "
            f"{len(ots)} OT de la agenda del {fecha} "
            f"(¿versión antigua o incompleta?). No se modificó nada. "
            f"Use --forzar únicamente si el resultado es correcto.",
            file=sys.stderr,
        )
        return 2

    estados_todos = cargar_json(estados_path, {})
    estados_todos[fecha] = {
        ot: estado_fresco.get(ot, "cancelada")
        for ot in ots
    }
    guardar_json(estados_path, estados_todos)

    print(
        f"OK -> {estados_path.name} actualizado "
        f"({len(estados_todos[fecha])} OT del {fecha})."
    )

    especialistas_todos = cargar_json(
        especialistas_path,
        {},
    )
    especialistas_todos[fecha] = {
        ot: et_fresco[ot]
        for ot in ots
        if ot in et_fresco
    }
    guardar_json(
        especialistas_path,
        especialistas_todos,
    )

    print(
        f"OK -> {especialistas_path.name} actualizado "
        f"({len(especialistas_todos[fecha])} OT con especialista)."
    )

    nuevas = [
        actividad
        for actividad in construir_actividades(df)
        if actividad.get("ot")
        and actividad["ot"] not in info_actividad
        and estado_fresco.get(
            actividad["ot"],
            "cancelada",
        ) not in ESTADOS_INVALIDOS
    ]

    nuevas_todos = cargar_json(nuevas_path, {})
    nuevas_todos[fecha] = nuevas
    guardar_json(nuevas_path, nuevas_todos)

    if nuevas:
        ordenes_nuevas = ", ".join(
            actividad["ot"]
            for actividad in nuevas
        )
        print(
            f"OK -> {nuevas_path.name} actualizado "
            f"({len(nuevas)} orden(es) nueva(s): "
            f"{ordenes_nuevas})."
        )
    else:
        print(
            f"OK -> {nuevas_path.name} actualizado "
            "(0 órdenes nuevas)."
        )

    reasignaciones = cargar_json(reasign_path, {}) or {}
    overrides = reasignaciones.get(fecha, {})
    caidas = []

    for ot, actividad in info_actividad.items():
        auditor = (
            overrides[ot]
            if ot in overrides
            else actividad.get("auditor")
        )
        estado = estado_fresco.get(ot, "cancelada")

        if auditor and estado in ESTADOS_INVALIDOS:
            caidas.append(
                (
                    ot,
                    actividad.get("nombre"),
                    auditor,
                    estado,
                )
            )

    hora = ahora.strftime("%H:%M")

    if not caidas:
        print(
            f"OK -- {fecha} {hora}: órdenes al día. "
            "Ninguna actividad asignada apareció cancelada, "
            "suspendida o reprogramada."
        )
    else:
        print(
            f"OK -- {fecha} {hora}: órdenes al día. "
            f"{len(caidas)} actividad(es) asignada(s) caída(s). "
            "No se reasignan; se activa el backup desde el dashboard:"
        )

        for ot, nombre, auditor, estado in sorted(caidas):
            print(
                f"  - OT {ot} ({nombre}), "
                f"asignada a {auditor}: {estado}."
            )

    return 0


if __name__ == "__main__":
    sys.exit(main())
