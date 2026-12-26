#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_dashboard_data_base.py
-----------------------------
Genera formulario_auditoria.json (el mismo formato que antes) leyendo
UNICAMENTE base_auditoria.xlsx -- Valeria, 02/11/2026: desde noviembre ya no se
usa Formulario Auditoria.xlsx ni Base_OFSC.xlsx.

  * El tecnico ya viene en la base (columna "especialista"), no hay cruce.
  * El turno sale de "rango_horario": por ejemplo AM (09:00-13:00) -> AM.
  * Solo se leen filas con scheduled_date >= --desde (por defecto 2026-11-01).
  * Octubre y antes NO se reprocesa: se conserva tal cual lo que ya tenia
    --existente (data/output/formulario_auditoria.json), solo las filas con
    fecha_iso < --desde. Asi "top 5 del mes anterior" y los graficos
    historicos siguen funcionando.
  * Cuestionario de 29 preguntas (hoja Cuestionario_match de
    Cuestionario_Auditor_QA_7.10.xlsx): mismos 6 modulos y mismos pesos que
    antes (Vehicular 10, Herramientas 10, SST 10, Lineamiento Externo 25,
    Lineamiento Interno 25, Trato al Cliente 20), 7 criticos, SIN penalidades.
  * Respuestas: 1 = Cumple, 2 = No Cumple, 3 = No Aplica (glosario de Valeria).
    Igual que en el calculo anterior, "No Aplica" o vacio cuenta como cumplido.

Uso:
    python scripts/build_dashboard_data_base.py --base "C:\\...\\base_auditoria.xlsx"
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys

import pandas as pd

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from build_dashboard_data import unificar_nombres_tecnicos  # noqa: E402
from normalizar_nombres import canon_distrito, canon_nombre_et  # noqa: E402

DESDE_DEFECTO = "2026-11-01"

# n -> (columna de la base, texto de la pregunta, aplica en auditoria en frio)
PREGUNTAS = {
    1: ("SST_1", "¿El especialista se encuentra correctamente registrado en OFSC?", False),
    2: ("SST_2", "¿El especialista emplea los EPPs completos?", False),
    3: ("SST_3", "¿El especialista realizó el ATS y el PETAR, debidamente completados de acuerdo a los lineamientos establecidos por el área de SST de la empresa?", False),
    4: ("SST_4", "¿El especialista cuenta con arnés de seguridad en trabajos de altura?", False),
    5: ("VEH_1", "¿El vehiculo cumple con el brandeo, condiciones de impecabilidad y orden adecuado?", False),
    6: ("VEH_3", "¿El especialista cuenta con toda la documentación del vehículo vigente?", False),
    7: ("VEH_4", "¿El vehículo cumple con las condiciones y elementos de seguridad requeridos para su correcta operación?", False),
    8: ("HERR_1", "¿El especialista cuenta con las herramientas, equipos y ferretería necesarios y suficientes para ejecutar correctamente la instalación?", False),
    9: ("HERR_2", "¿El especialista cuenta con su KIT de fibra para la ejecución de la instalación?", False),
    10: ("LINEXT_1", "¿El especialista emplea su escalera correctamente asegurada?", False),
    11: ("LINEXT_2", "¿El especialista usa los conos de seguridad y barras retráctiles según lo establecido?", True),
    12: ("LINEXT_3", "¿El especialista hace uso correcto del arnés de seguridad?", False),
    13: ("LINEXT_4", "¿El especialista realiza la acometida dentro del rango permitido de tendido externo (máx. 400 metros)?", True),
    14: ("LINEXT_5", "¿El especialista emplea la técnica denominada 'falso medio tramo' de manera correcta?", True),
    15: ("LINEXT_6", "¿El especialista hace uso de templadores y Chapa Q según el lineamiento establecido?", True),
    16: ("LINEXT_7", "¿El área externa de trabajo queda limpia y ordenada tras la instalación?", True),
    17: ("LININT_1", "¿El especialista coloca el anclaje de forma segura y con tarugos adecuados en la fachada del cliente?", True),
    18: ("LININT_2", "¿El especialista realiza el correcto tendido interno de la fibra óptica (F.O.) siguiendo los lineamientos?", True),
    19: ("LININT_3", "¿El cable drop no comparte ducto con cables de energía y sigue una ruta segura?", True),
    20: ("LININT_4", "¿El especialista coordina previamente con el cliente la ubicación de los equipos (ONT, roseta)?", True),
    21: ("LININT_5", "¿La roseta se instala de manera correcta, fijada y con acabado estético?", True),
    22: ("LININT_6", "¿El especialista realiza correctamente el etiquetado (roseta, patch cord, equipos)?", True),
    23: ("LININT_8", "¿Se validó la diferencia de potencia entre la caja NAP y la roseta del cliente, confirmando que no superé el umbral de 1.5 dB?", False),
    24: ("LININT_9", "¿El especialista realiza la instalación manteniendo el área de trabajo ordenada y limpia, dejando el espacio sin residuos y cuidando la infraestructura del cliente, con un acabado estético adecuado?", False),
    25: ("LININT_12", "¿Se validó con el cliente que la velocidad contratada se cumpla y que el wifi tenga cobertura en los principales ambientes de la vivienda?", True),
    26: ("CLI_1", "¿El especialista se presentó dentro del horario programado?", True),
    27: ("CLI_2", "¿El especialista cuenta con su kit de limpieza para la instalación?", False),
    28: ("CLI_3", "¿El especialista se identifica y se presenta correctamente ante el cliente, mostrando sus datos y fotocheck y utilizando el uniforme establecido?", True),
    29: ("CLI_5", "¿El especialista brindó una atención amable y resolvió satisfactoriamente las consultas del cliente?", True),
}

MODULOS = [
    {"nombre": "Checklist Vehicular", "peso": 10.0, "preguntas": [5, 6, 7]},
    {"nombre": "Checklist Herramientas", "peso": 10.0, "preguntas": [8, 9]},
    {"nombre": "Checklist Seguridad (SST)", "peso": 10.0, "preguntas": [1, 2, 3, 4]},
    {"nombre": "Checklist Lineamiento Externo", "peso": 25.0, "preguntas": [10, 11, 12, 13, 14, 15, 16]},
    {"nombre": "Checklist Lineamiento Interno", "peso": 25.0, "preguntas": [17, 18, 19, 20, 21, 22, 23, 24, 25]},
    {"nombre": "Checklist Trato al Cliente", "peso": 20.0, "preguntas": [26, 27, 28, 29]},
]

# SST_4, LINEXT_1, LINEXT_3, LININT_3, LININT_5, LININT_8, LININT_12
CRITICAS = {4, 10, 12, 19, 21, 23, 25}

NO_CUMPLE = 2  # 1 = Cumple, 2 = No Cumple, 3 = No Aplica

AUDITORES = {  # OPERADORVALIDACION (en minusculas) -> nombre que usa el dashboard
    "mateo andres rojas medina": "Mateo Rojas",
    "campos vera díego andres": "Diego Campos",
    "campos vera diego andres": "Diego Campos",
    "luciano lucas paredes rios": "Lucas Paredes",
    "salas ortega bruno javier": "Bruno Salas",
    "bsalas": "Bruno Salas",
}

ESTADO_FINAL = {1: "cancelada", 2: "reprogramada", 3: "fallida", 4: "finalizada", 5: "no terminado"}

PARTNER = {"ALFAC": "ALFA", "ALFA": "ALFA", "BETA": "BETA"}


def _turno(rango) -> str:
    if pd.isna(rango):
        return ""
    texto = str(rango).strip().upper()
    if texto.startswith("AM"):
        return "AM"
    if texto.startswith("PM"):
        return "PM"
    return ""


def _distrito(txt) -> str:
    if pd.isna(txt):
        return ""
    t = str(txt).strip().title()
    for w in (" De ", " Del ", " La ", " Los ", " Las "):
        t = t.replace(w, w.lower())
    return t


def _prefijo_socio_fuera(n: str) -> str:
    for p in ("BETA_", "ALFA_", "ALFAC_"):
        if n.upper().startswith(p):
            return n[len(p):].strip()
    return n


def calcular(row, es_frio: bool):
    """(puntaje_final, hallazgos, respuestas, modulos) con los pesos de siempre. Igual que antes,
    "No Aplica" o vacio cuenta como cumplido (score 1.0)."""
    total = peso_activo = 0.0
    hallazgos = []
    respuestas = {"cumple": 0, "no_cumple": 0, "no_aplica": 0, "sin_respuesta": 0}
    modulos = []
    for mod in MODULOS:
        activas = [p for p in mod["preguntas"] if (PREGUNTAS[p][2] or not es_frio)]
        if not activas:
            continue
        ppeso = mod["peso"] / len(activas)
        peso_activo += mod["peso"]
        conteo = {"cumple": 0, "no_cumple": 0, "no_aplica": 0, "sin_respuesta": 0}
        for p in activas:
            col, texto, _ = PREGUNTAS[p]
            v = row.get(col)
            codigo = None
            if pd.notna(v):
                try:
                    codigo = int(float(v))
                except (TypeError, ValueError):
                    codigo = None
            if codigo == 1:
                respuestas["cumple"] += 1
                conteo["cumple"] += 1
                total += ppeso
            elif codigo == NO_CUMPLE:
                respuestas["no_cumple"] += 1
                conteo["no_cumple"] += 1
                hallazgos.append({"descripcion": f"{p}. {texto}", "critico": p in CRITICAS})
            elif codigo == 3:
                respuestas["no_aplica"] += 1
                conteo["no_aplica"] += 1
                total += ppeso
            else:
                respuestas["sin_respuesta"] += 1
                conteo["sin_respuesta"] += 1
                total += ppeso
        evaluadas = conteo["cumple"] + conteo["no_cumple"]
        modulos.append({
            "nombre": mod["nombre"].replace("Checklist ", ""),
            **conteo,
            "evaluadas": evaluadas,
            "cumplimiento_pct": round(conteo["cumple"] * 100 / evaluadas, 2) if evaluadas else None,
        })
    final = round(total * 100 / peso_activo, 2) if 0 < peso_activo < 100 else round(total, 2)
    return final, hallazgos, respuestas, modulos


def construir_auditorias(ruta_base: str, desde: str, correos: dict, excluidas: set | None = None) -> list[dict]:
    df = pd.read_excel(ruta_base, sheet_name=0)
    faltan = [c for c in ("work_order", "scheduled_date", "especialista", "rango_horario", "status_label") if c not in df.columns]
    if faltan:
        sys.exit(f"ERROR: base_auditoria.xlsx no tiene las columnas {faltan}.")
    df["_f"] = pd.to_datetime(df["scheduled_date"], errors="coerce")
    df = df[df["_f"].notna() & (df["_f"] >= pd.Timestamp(desde))].sort_values("_f", kind="stable")

    # Una auditoria unica se identifica por ID de actividad (aid) + OT
    # (work_order). La base puede repetir la misma combinacion en mas de una
    # fila; en ese caso se conserva la ultima aparicion del archivo. Una misma
    # OT con otro aid sigue siendo una auditoria distinta y se mantiene.
    def clave_entera(valor) -> str:
        if pd.isna(valor):
            return ""
        texto = str(valor).strip()
        if texto.lower() in ("", "nan", "none"):
            return ""
        try:
            return str(int(float(texto)))
        except (TypeError, ValueError):
            return texto

    df["_k_id"] = df["aid"].map(clave_entera) if "aid" in df.columns else ""
    df["_k_ot"] = df["work_order"].map(clave_entera)
    suspendidas = df["status_label"].fillna("").astype(str).str.strip().str.casefold().isin(("suspendido", "suspendida"))
    prueba = df["especialista"].fillna("").astype(str).str.strip().str.casefold().str.match(r"^fu[_\s-]*prueba(?:\b|[_\s-]|$)")
    suspendida_conocida = df["_k_id"].eq("000000") & df["_k_ot"].eq("000000000")
    omitidas = df[suspendidas | prueba | suspendida_conocida]
    if excluidas is not None:
        excluidas.update(zip(omitidas["_k_id"], omitidas["_k_ot"]))
    if len(omitidas):
        print(f"      {len(omitidas)} fila(s) omitida(s): {int((suspendidas | suspendida_conocida).sum())} suspendida(s), {int(prueba.sum())} de FU_Prueba.")
    df = df[~(suspendidas | prueba | suspendida_conocida)]
    antes = len(df)
    df = df.drop_duplicates(subset=["_k_id", "_k_ot"], keep="last")
    duplicadas = antes - len(df)
    if duplicadas:
        print(f"      {duplicadas} fila(s) duplicada(s) por aid + work_order omitida(s).")

    out = []
    for _, row in df.iterrows():
        ot = str(row.get("work_order", "")).strip().replace(".0", "")
        if not ot or ot.lower() in ("nan", "none"):
            continue
        es_frio = str(row.get("TIPO", "")).strip().replace(".0", "") == "2"
        puntaje, halls, respuestas, modulos = calcular(row, es_frio)
        crit = [h for h in halls if h["critico"]]
        crudo = "" if pd.isna(row.get("OPERADORVALIDACION")) else str(row.get("OPERADORVALIDACION")).strip()
        auditor = AUDITORES.get(crudo.lower(), crudo)
        if crudo and crudo.lower() not in AUDITORES:
            print(f"      AVISO: auditor sin alias conocido: {crudo!r} (OT {ot})")
        tc = row.get("TIPO_CIERRE")
        estado = ESTADO_FINAL.get(int(tc), "") if pd.notna(tc) else ""
        esp = row.get("especialista")
        aid = row.get("aid")
        rango = "" if pd.isna(row.get("rango_horario")) else str(row.get("rango_horario")).strip()
        out.append({
            "auditor": auditor,
            "correo": correos.get(auditor, ""),
            "fecha": row["_f"].strftime("%d/%m/%Y"),
            "fecha_iso": row["_f"].strftime("%Y-%m-%d"),
            "ot": ot,
            "turno": _turno(rango),
            "rango_horario": rango,
            "partner": PARTNER.get(str(row.get("company", "")).strip().upper(), str(row.get("company", "")).strip()),
            "distrito": _distrito(row.get("district")),
            "tipo": "Auditoría en Frío" if es_frio else "Auditoría en Caliente",
            "recurso": _prefijo_socio_fuera(str(esp).strip()) if pd.notna(esp) else "",
            "id_wo": str(int(float(aid))) if pd.notna(aid) else "",
            "cumplimiento_pct": round(puntaje),
            "incumplimientos": len(halls),
            "criticos": len(crit),
            "criticos_detalle": [h["descripcion"] for h in crit],
            "hallazgos_normales": [h["descripcion"] for h in halls if not h["critico"]],
            "respuestas_cumple": respuestas["cumple"],
            "respuestas_no_cumple": respuestas["no_cumple"],
            "respuestas_no_aplica": respuestas["no_aplica"],
            "respuestas_sin_respuesta": respuestas["sin_respuesta"],
            "modulos": modulos,
            "estado_final": estado,
            "status_label": str(row.get("status_label") or "").strip() if pd.notna(row.get("status_label")) else "",
            "aprobado": bool(puntaje >= 80.0 and not crit),
        })
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--base", required=True, help="Ruta a base_auditoria.xlsx")
    ap.add_argument("--desde", default=DESDE_DEFECTO, help="Primer dia que se lee de la base (YYYY-MM-DD)")
    ap.add_argument("--existente", default="data/output/formulario_auditoria.json",
                    help="JSON ya generado con la fuente vieja; se conserva lo anterior a --desde")
    ap.add_argument("--salida", default="data/output/formulario_auditoria.json")
    ap.add_argument("--salida-dashboard", default="dashboard/data/formulario_auditoria.json")
    args = ap.parse_args()

    if not os.path.exists(args.base):
        print(f"AVISO: no se encontro {args.base} -- no se toca nada (¿OneDrive sincronizando?).")
        sys.exit(0)

    existentes = []
    previas = []
    if os.path.exists(args.existente):
        with open(args.existente, encoding="utf-8") as f:
            existentes = json.load(f).get("auditorias", [])
        previas = [a for a in existentes if (a.get("fecha_iso") or "") < args.desde
                   and str(a.get("estado_final") or "").strip().casefold() not in ("suspendida", "suspendido")
                   and str(a.get("status_label") or "").strip().casefold() not in ("suspendida", "suspendido")
                   and not re.match(r"^fu[_\s-]*prueba(?:\b|[_\s-]|$)", str(a.get("recurso") or "").strip().casefold())]
    else:
        print(f"AVISO: no existe {args.existente}; solo saldra lo de {args.desde} en adelante.")
    correos = {}
    for a in previas:
        if a.get("correo"):
            correos.setdefault(a["auditor"], a["correo"])

    excluidas = set()
    nuevas = construir_auditorias(args.base, args.desde, correos, excluidas)

    # Protección de histórico: la actualización nunca puede borrar una
    # auditoría ya publicada desde --desde. Se compara por la llave funcional
    # aid + OT (id_wo + ot en el JSON). Si SharePoint llega incompleto, se
    # cancela antes de escribir ambos JSON.
    actuales = [a for a in existentes if (a.get("fecha_iso") or "") >= args.desde]
    clave = lambda a: (str(a.get("id_wo") or "").strip(), str(a.get("ot") or "").strip())
    claves_actuales = {clave(a) for a in actuales}
    claves_nuevas = {clave(a) for a in nuevas}
    faltantes = sorted(claves_actuales - claves_nuevas - excluidas)
    if faltantes:
        muestra = ", ".join(f"ID {i or 'vacío'} / OT {ot or 'vacía'}" for i, ot in faltantes[:10])
        resto = f" y {len(faltantes) - 10} más" if len(faltantes) > 10 else ""
        sys.exit(
            f"ERROR: la nueva base no trae {len(faltantes)} auditoría(s) ya publicada(s) "
            f"desde {args.desde}: {muestra}{resto}. No se modificó ningún JSON."
        )

    auditorias = previas + nuevas
    unificar_nombres_tecnicos(auditorias)
    # Distritos con un solo formato (Valeria, 03/11/2026), tambien en las filas historicas.
    for a_ in auditorias:
        a_["distrito"] = canon_distrito(a_.get("distrito"))
        # Nombre corto del ET (Apellido Nombre) en todo el dashboard (Valeria, 03/11/2026).
        if a_.get("recurso"):
            a_["recurso"] = canon_nombre_et(a_["recurso"])

    # Misma cuenta de antes: cada hallazgo de cada auditoria suma 1 a su pregunta.
    frecuencia: dict = {}
    for a in auditorias:
        for d in list(a.get("criticos_detalle", [])) + list(a.get("hallazgos_normales", [])):
            frecuencia[d] = frecuencia.get(d, 0) + 1
    salida = {"auditorias": auditorias,
              "incumplimientos_frecuentes": sorted(frecuencia.items(), key=lambda x: -x[1])}

    for ruta in {args.salida, args.salida_dashboard}:
        if ruta:
            os.makedirs(os.path.dirname(ruta) or ".", exist_ok=True)
            with open(ruta, "w", encoding="utf-8") as f:
                json.dump(salida, f, ensure_ascii=False, indent=2)

    sin_tec = sum(1 for a in nuevas if not a["recurso"])
    print(f"OK -> {len(previas)} auditorias anteriores a {args.desde} (conservadas) + {len(nuevas)} nuevas desde la base.")
    print(f"      {len(nuevas) - sin_tec}/{len(nuevas)} nuevas con tecnico.")


if __name__ == "__main__":
    main()
