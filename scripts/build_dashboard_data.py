#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_dashboard_data.py
------------------------
Genera los datos reales para el dashboard (pestaña "Tecnicos auditados")
a partir de:
  - Formulario Auditoria.xlsx  (respuestas reales del formulario, 38 preguntas)
  - Base_OFSC.xlsx             (historico OFSC -- se usa SOLO para obtener el
    nombre del tecnico instalador via cruce por Orden de trabajo, ya que el
    formulario no lo registra)

Reutiliza la MISMA logica de calculo de cumplimiento que
scripts/generar_informes.py (modulos, pesos, preguntas criticas) para que
los porcentajes coincidan exactamente con los informes .docx que ya genera
Valeria -- no se reinventa el calculo.

Uso:
    python scripts/build_dashboard_data.py \
        --formulario "ruta/Formulario Auditoria.xlsx" \
        --ofsc "ruta/Base_OFSC.xlsx" \
        --salida data/output/formulario_auditoria.json

Copia para el dashboard (Valeria, 17/09/2026): ademas de --salida (que
sigue usando scripts/assign_auditors.py para la exclusion de tecnicos ALFA,
sin tocar ese default), este script AHORA TAMBIEN guarda una copia
identica en dashboard/data/formulario_auditoria.json -- Render solo
publica la carpeta dashboard/ como sitio (ver server/app.py), asi que el
JSON de --salida (fuera de esa carpeta) nunca llegaba al navegador. El
dashboard (dashboard/index.html, funcion cargarFormularioAuditoriaLive)
ahora lee esa copia para refrescar solo el grafico "Auditorias por
especialista", los KPIs de "Historico y calidad" y el aviso de excluidos
ALFA -- si el archivo no existe todavia o falla la carga, el dashboard se
queda con los datos embebidos de siempre, nunca se rompe por esto.

IMPORTANTE para la tarea programada de la 1pm: la copia nueva
(dashboard/data/formulario_auditoria.json) tiene que quedar incluida en el
mismo "git add" que ya sube data/output/formulario_auditoria.json al repo
-- si el script/tarea que corre a la 1pm hace "git add" apuntando a
archivos puntuales (en vez de "git add -A" o "git add ."), hay que sumarle
esta ruta nueva a mano, si no la copia se genera en la computadora de
Valeria pero nunca se sube a GitHub/Render.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
import unicodedata

import pandas as pd

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from generar_informes import (  # noqa: E402
    leer_formulario_completo,
    build_column_map,
    calcular_modulo,
    MODULOS,
)

# El Formulario a veces trae al mismo auditor con un nombre distinto al que
# usa config/auditores.json (confirmado por Valeria: "Luciano Paredes" en
# el Formulario es la misma persona que "Lucas Paredes"). Se normaliza
# aca para que el dashboard no los muestre como dos personas distintas.
ALIAS_AUDITOR = {
    "Luciano Paredes": "Lucas Paredes",
}


def _sin_tildes(s: str) -> str:
    return unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode("ascii")


def _en_formato_titulo(s: str) -> str:
    """'PEREZ LOPEZ JUAN CARLOS' / 'muñoz pedro' -> 'Perez Lopez Juan Carlos'."""
    return " ".join(w.capitalize() for w in s.split() if w)


def unificar_nombres_tecnicos(auditorias: list[dict]) -> None:
    """Unifica el nombre del tecnico (campo 'recurso'), en el lugar, sobre la
    lista completa de auditorias ya armada.

    Hallazgo de Valeria el 14/09/2026 (capturas de pantalla del grafico
    "Auditorias por especialista" filtrado por socio): el mismo tecnico
    aparecia repetido con formatos distintos segun de donde salio el cruce
    de OT -> tecnico, partiendo sus auditorias en 2 o hasta 3 barras
    distintas del grafico y contandolo varias veces en "Tecnicos
    evaluados":
      - Base_OFSC.xlsx a veces solo trae "Apellido Nombre" (2 palabras),
        ej. "Perez Juan".
      - mapa_tecnicos_ofsc.json (scraper de OFSC, ver
        scripts/actualizar_mapa_tecnicos.py) trae el nombre completo, a
        veces con un prefijo de socio pegado adelante, ej. "ALFA_PEREZ
        LOPEZ JUAN CARLOS" o sin prefijo "PEREZ LOPEZ JUAN CARLOS".
    Importante: ese prefijo BETA_/ALFA_ es el socio con el que OFSC tiene
    catalogado al tecnico, y NO tiene por que coincidir con el campo
    'partner' (Partner Auditado) de una auditoria puntual -- son 2 cosas
    distintas (un tecnico de un socio puede quedar registrado auditando
    una instalacion del otro socio). Por eso el prefijo se descarta SOLO
    para el nombre que se muestra; el filtro por socio del dashboard sigue
    usando 'partner', nunca el nombre del tecnico.

    Estrategia: si un nombre "corto" (2 palabras, "Apellido Nombre") y un
    nombre "largo" (nombre completo, con o sin prefijo de socio) comparten
    el primer apellido y el primer o segundo nombre, se asume que son la
    misma persona y se deja el nombre largo (mas completo) como canonico.
    Todo se devuelve en formato "Titulo" (una sola mayuscula inicial por
    palabra) para que se vea igual sin importar como vino de origen.
    """
    PREFIJOS_SOCIO = ("BETA_", "ALFA_")

    def _sin_prefijo(n: str) -> str:
        for p in PREFIJOS_SOCIO:
            if n.upper().startswith(p):
                return n[len(p):].strip()
        return n

    nombres_crudos = sorted({a["recurso"] for a in auditorias if a.get("recurso")})
    largos = [n for n in nombres_crudos if len(_sin_prefijo(n).split()) != 2]

    # candidatos "largos" indexados por (primer apellido, un nombre de pila)
    largo_index: dict[tuple[str, str], str] = {}
    for n in largos:
        limpio = _sin_tildes(_sin_prefijo(n)).upper()
        palabras = limpio.split()
        claves = []
        if len(palabras) == 4:
            claves.append((palabras[0], palabras[2]))
        elif len(palabras) == 3:
            claves.append((palabras[0], palabras[1]))
            claves.append((palabras[0], palabras[2]))
        for clave in claves:
            largo_index.setdefault(clave, _sin_prefijo(n))

    canon: dict[str, str] = {}
    for n in nombres_crudos:
        base = _sin_prefijo(n)
        if len(base.split()) == 2:
            clave = tuple(_sin_tildes(base).upper().split())
            if clave in largo_index:
                base = largo_index[clave]
            else:
                # 29/09/2026: el Power BI a veces trae "Apellido Nombre" y el
                # mapa OFSC "Nombre ... Apellido" (ej. "Flores Francisco" vs
                # "Francisco Antonio Flores Medina"): se une si las 2
                # palabras cortas estan dentro del nombre largo, en cualquier
                # orden, y hay UN solo candidato.
                pal = set(clave)
                cands = {
                    _sin_prefijo(n) for n in largos
                    if pal <= set(_sin_tildes(_sin_prefijo(n)).upper().split())
                }
                if len(cands) == 1:
                    base = next(iter(cands))
        canon[n] = _en_formato_titulo(base)

    for a in auditorias:
        if a.get("recurso"):
            a["recurso"] = canon[a["recurso"]]


def _limpiar_id_wo(v) -> str:
    """'100001.0' / 100001 / ' 100001 ' -> '100001'; vacio o NaN -> ''."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    t = str(v).strip()
    if t.lower() == "nan":
        return ""
    return t[:-2] if t.endswith(".0") else t


def cargar_wo_especialista(ruta_csv: str | None) -> dict:
    """Lee el export del Power BI (Formulario x Base OFSC) y devuelve
    {ID WO: "Apellido Nombre"} -- el tecnico REAL de cada instalacion.

    Valeria (29/09/2026): el Power BI cuenta auditorias por ID WO y el
    tecnico sale de la Base OFSC por WO; el dashboard lo buscaba solo por OT
    (mapa_tecnicos_ofsc.json, gana el ultimo visto) y por eso algunos
    tecnicos no cuadraban. Con este archivo el tecnico se toma por ID WO y
    el dashboard queda igual al Power BI. Es OPCIONAL: si no existe, todo
    sigue como antes (cruce por OT).

    Columnas que usa (nombres del export del Power BI): "ID WO" y
    "Especialista" (si no viene, usa "Especialista G" quitando el grupo) y,
    opcional, "Orden de Trabajo" (para desempatar WO compartidos).
    """
    import csv

    if not ruta_csv or not os.path.exists(ruta_csv):
        return {}
    mapa: dict = {}
    por_ot: dict = {}
    with open(ruta_csv, encoding="utf-8-sig", newline="") as f:
        for fila in csv.DictReader(f):
            wo = _limpiar_id_wo(fila.get("ID WO", ""))
            et = (fila.get("Especialista") or "").strip()
            if not et:
                et = (fila.get("Especialista G") or "").split("|")[-1].strip()
            ot = _limpiar_id_wo(fila.get("Orden de Trabajo", ""))
            if wo and et:
                mapa[wo] = et
                # Un mismo ID WO puede venir en 2 OT con tecnicos distintos
                # (pasa con 100001 y 100002): la clave "OT|WO" desempata.
                if ot:
                    mapa[f"{ot}|{wo}"] = et
                    por_ot.setdefault(ot, set()).add(et)
    # Ultimo recurso: si el auditor tipeo mal el ID WO en el Formulario (pasa),
    # la OT igual identifica al tecnico -- solo si la OT tiene UN solo tecnico.
    for ot, ets in por_ot.items():
        if len(ets) == 1:
            mapa[f"OT:{ot}"] = next(iter(ets))
    return mapa


def normalizar_auditor(nombre: str) -> str:
    return ALIAS_AUDITOR.get(nombre, nombre)


def cargar_mapa_tecnicos(ruta_ofsc: str | None, ruta_mapa_acumulado: str | None = None) -> dict:
    """OT -> nombre del tecnico instalador.

    Combina 2 fuentes (07/09/2026, ver hallazgo de esa fecha en el doc del
    proyecto):
      - Base_OFSC.xlsx (ruta_ofsc): archivo que Valeria mantenia a mano --
        cubre lo historico hasta la ultima vez que alguien lo actualizo.
      - mapa_tecnicos_ofsc.json (ruta_mapa_acumulado): se arma solo, dia a
        dia, con el export reducido que ya descarga el scraper de OFSC en
        GitHub Actions (ver scripts/actualizar_mapa_tecnicos.py) -- no
        depende de que nadie lo actualice. Si hay OT en ambas fuentes, esta
        gana, por ser la mas reciente/confiable.
    Cualquiera de las 2 puede faltar; si faltan ambas, devuelve {}.
    """
    mapa: dict = {}
    if ruta_ofsc:
        df = pd.read_excel(ruta_ofsc)
        df["Orden de trabajo"] = (
            df["Orden de trabajo"].astype(str).str.replace(".0", "", regex=False).str.strip()
        )
        for _, row in df.iterrows():
            ot = row.get("Orden de trabajo", "")
            tec = row.get("Especialista", "")
            if ot and ot != "nan" and pd.notna(tec) and ot not in mapa:
                mapa[ot] = str(tec).strip()

    if ruta_mapa_acumulado and os.path.exists(ruta_mapa_acumulado):
        with open(ruta_mapa_acumulado, encoding="utf-8") as f:
            acumulado = json.load(f)
        for ot, info in acumulado.items():
            especialista = info.get("especialista") if isinstance(info, dict) else info
            if especialista:
                mapa[ot] = str(especialista).strip()

    return mapa


RUTA_BASE_OFSC_DEFECTO = (
    r"C:\Users\usuario\OneDrive\1_QA\Base OFSC\Base_OFSC_.xlsx"
)


def cargar_base_ofsc(ruta_ofsc: str | None) -> dict:
    """Lee SOLO la Base OFSC y arma 3 indices para cruzar con el Formulario:

      - "OT|ID WO" -> tecnico   (cruce exacto, el que manda)
      - "OT"       -> tecnico   (si el auditor tipeo mal el ID WO)
      - "WO"       -> tecnico   (si el auditor tipeo mal la OT)

    Valeria (29/09/2026): el tecnico sale de Base OFSC cruzando por Orden de
    trabajo + ID WO (el Formulario ya trae ambos). Si una OT/WO aparece en
    varias filas gana la de fecha mas reciente. Devuelve {} si el archivo no
    existe (el dashboard igual se genera, solo que sin tecnico).
    """
    vacio = {"ot_wo": {}, "ot": {}, "wo": {}}
    if not ruta_ofsc or not os.path.exists(ruta_ofsc):
        return vacio
    df = pd.read_excel(ruta_ofsc)
    col_esp = "Especialista" if "Especialista" in df.columns else "Recurso"
    if "Orden de trabajo" not in df.columns or col_esp not in df.columns:
        print("      AVISO: la Base OFSC no tiene 'Orden de trabajo' + 'Especialista' -- sin tecnicos.")
        return vacio
    df["_ot"] = df["Orden de trabajo"].map(_limpiar_id_wo)
    df["_wo"] = df["ID WO"].map(_limpiar_id_wo) if "ID WO" in df.columns else ""
    if "Fecha" in df.columns:
        df = df.assign(_f=pd.to_datetime(df["Fecha"], errors="coerce")).sort_values("_f", kind="stable")
    ind = {"ot_wo": {}, "ot": {}, "wo": {}, "ultima_fecha": None}
    if "_f" in df.columns and df["_f"].notna().any():
        ind["ultima_fecha"] = df["_f"].max().strftime("%Y-%m-%d")
    for _, r in df.iterrows():
        tec = r.get(col_esp)
        if pd.isna(tec) or not str(tec).strip():
            continue
        tec = str(tec).strip()
        ot, wo = r["_ot"], r["_wo"]
        if ot and wo:
            ind["ot_wo"][f"{ot}|{wo}"] = tec
        if ot:
            ind["ot"][ot] = tec
        if wo:
            ind["wo"][wo] = tec
    return ind


def procesar(ruta_formulario: str, ruta_ofsc: str | None, ruta_salida: str,
             ruta_mapa_tecnicos: str | None = None,
             ruta_salida_dashboard: str | None = "dashboard/data/formulario_auditoria.json",
             ruta_wo_especialista: str | None = None) -> None:
    # calcular_modulo() de generar_informes.py imprime un aviso [DETALLE] por
    # cada incumplimiento (util para depurar un informe a la vez); con 60+
    # filas eso serian cientos de lineas, asi que se silencia temporalmente.
    import builtins as _builtins

    _print_original = _builtins.print

    def _print_filtrado(*a, **kw):
        if a and isinstance(a[0], str) and a[0].startswith("  [DETALLE]"):
            return
        _print_original(*a, **kw)

    _builtins.print = _print_filtrado

    # leer_formulario_completo junta las 2 hojas del Excel ("Data", numeracion
    # vieja de 38 preguntas, y "Data1", numeracion nueva de 39 desde que se
    # agrego la pregunta del arnes el 01/09/2026) en un solo DataFrame ya
    # normalizado y con la misma numeracion de pregunta para ambas.
    df = leer_formulario_completo(ruta_formulario)
    col_map = build_column_map(df.columns)
    if not ruta_ofsc and os.path.exists(RUTA_BASE_OFSC_DEFECTO):
        ruta_ofsc = RUTA_BASE_OFSC_DEFECTO
    base_ofsc = cargar_base_ofsc(ruta_ofsc)
    print(f"      Base OFSC: {len(base_ofsc['ot_wo'])} pares OT+ID WO ({ruta_ofsc or 'sin archivo'}).")
    if not base_ofsc["ot_wo"]:
        print("      AVISO: no se pudo leer la Base OFSC -- ninguna auditoria tendra tecnico.")
    # Fuentes viejas: solo si se piden a proposito (--mapa-tecnicos / --wo-especialista).
    mapa_tecnicos = cargar_mapa_tecnicos(None, ruta_mapa_tecnicos) if ruta_mapa_tecnicos else {}
    wo_especialista = cargar_wo_especialista(ruta_wo_especialista)

    auditorias = []
    frecuencia: dict = {}

    for _, row in df.iterrows():
        ot = str(row.get("Orden de trabajo", "")).strip().replace(".0", "")
        if not ot or ot.lower() in ("nan", "nat", "none"):
            continue

        tipo_aud = str(row.get("Tipo de Auditoria", "")).strip()
        tipo_aud_norm = (
            tipo_aud.lower()
            .replace("í", "i").replace("ó", "o").replace("á", "a")
            .replace("é", "e").replace("ú", "u")
        )
        es_frio = "frio" in tipo_aud_norm

        puntaje_total = 0.0
        peso_activo = 0.0
        hallazgos_fila = []
        for mod in MODULOS:
            ob, mx, halls, na = calcular_modulo(row, mod, col_map, es_frio)
            if not na:
                puntaje_total += ob
                peso_activo += mx
                hallazgos_fila.extend(halls)

        puntaje_final = (
            round(puntaje_total * 100 / peso_activo, 2)
            if 0 < peso_activo < 100
            else round(puntaje_total, 2)
        )
        criticos = [h for h in hallazgos_fila if h["critico"]]
        aprobado = puntaje_final >= 80.0 and not criticos

        for h in hallazgos_fila:
            # h['descripcion'] ya trae el numero de pregunta tal como aparece
            # en el Excel actual (ej. "35. Cuenta con su kit..."); no se usa
            # el id interno h['pregunta'] aqui porque no coincide con esa
            # numeracion visible (ver REMAP_PREGUNTA en generar_informes.py).
            clave = h["descripcion"]
            frecuencia[clave] = frecuencia.get(clave, 0) + 1

        fecha_raw = row.get("Fecha de Auditoria")
        try:
            fecha_dt = pd.to_datetime(fecha_raw)
            fecha_txt = fecha_dt.strftime("%d/%m/%Y")
            fecha_iso = fecha_dt.strftime("%Y-%m-%d")
        except Exception:
            fecha_txt = str(fecha_raw) if pd.notna(fecha_raw) else ""
            fecha_iso = ""

        # Fila sin fecha valida (fila vacia o columnas corridas en el Excel): se omite.
        if not fecha_iso:
            print(f"      AVISO: fila omitida (sin fecha valida) OT={ot!r}")
            continue

        auditorias.append(
            {
                "auditor": normalizar_auditor(str(row.get("Nombre", "")).strip()),
                "correo": str(row.get("Correo electronico", "")).strip(),
                "fecha": fecha_txt,
                "fecha_iso": fecha_iso,
                "ot": ot,
                "partner": str(row.get("Partner Auditado", "")).strip(),
                "distrito": str(row.get("Distrito de Auditoria", "")).strip(),
                "tipo": tipo_aud,
                # 'recurso' = tecnico instalador, obtenido SOLO por cruce de OT
                # con Base_OFSC (columna "Especialista" ahi = "Recurso" en
                # terminologia OFSC). Base_OFSC son instalaciones, no
                # auditorias -- no se usa ningun otro dato de ese archivo.
                # Si el ID WO viene en el export del Power BI, ese tecnico gana
                # (es el de la instalacion real); si no, cruce por OT como antes.
                "recurso": (
                    base_ofsc["ot_wo"].get(f"{ot}|{_limpiar_id_wo(row.get('ID WO', ''))}")
                    or base_ofsc["ot"].get(ot)
                    or base_ofsc["wo"].get(_limpiar_id_wo(row.get("ID WO", "")))
                    or wo_especialista.get(f"{ot}|{_limpiar_id_wo(row.get('ID WO', ''))}")
                    or wo_especialista.get(_limpiar_id_wo(row.get("ID WO", "")))
                    or wo_especialista.get(f"OT:{ot}")
                    or mapa_tecnicos.get(ot, "")
                ),
                # 'id_wo' = ID WO de la instalacion auditada (lo tipea el auditor en
                # el Formulario; solo existe desde la hoja "Data1", 01/09/2026 --
                # antes queda ""). El conteo de auditorias por especialista
                # (dashboard y motor de asignacion) cuenta ID WO distintos, igual
                # que el cruce Formulario x Base OFSC de Power BI (29/09/2026).
                "id_wo": _limpiar_id_wo(row.get("ID WO", "")),
                "cumplimiento_pct": round(puntaje_final),
                "incumplimientos": len(hallazgos_fila),
                "criticos": len(criticos),
                # Texto de cada incumplimiento critico de esta fila (pedido de
                # Valeria, 01/09/2026: ver el detalle del incumplimiento al
                # pasar el mouse sobre la fila en "Incumplimientos criticos
                # por especialista"). Vacio si no hubo ninguno critico.
                "criticos_detalle": [h["descripcion"] for h in criticos],
                # Hallazgos NORMALES (no criticos) de esta fila: texto de cada uno
                # (Valeria, 02/10/2026: tabla de hallazgos normales en Detalle).
                "hallazgos_normales": [h["descripcion"] for h in hallazgos_fila if not h["critico"]],
                # "Estado final de orden" tal como lo marca el auditor en el
                # Formulario (Finalizada, Reprogramada, Suspendida, Fallida...).
                # "" si esa fila no lo tiene.
                # Julio 2026: el Formulario viejo no tenia este campo y Valeria
                # confirmo que TODAS las de julio son "finalizada" (02/10/2026).
                "estado_final": (
                    ("finalizada" if fecha_iso.startswith("2026-07") else "")
                    if pd.isna(row.get("Estado final de orden"))
                    else str(row.get("Estado final de orden")).strip().lower()
                ),
                "aprobado": bool(aprobado),
            }
        )

    _builtins.print = _print_original

    # 14/09/2026: unifica el nombre del tecnico ANTES de calcular nada mas
    # (asi "Tecnicos evaluados", el grafico por especialista, etc. ya
    # cuentan una sola vez a cada persona, sin importar con que formato
    # vino su nombre desde Base_OFSC o el mapa acumulado del scraper).
    unificar_nombres_tecnicos(auditorias)

    incumplimientos_frecuentes = sorted(frecuencia.items(), key=lambda x: -x[1])

    salida = {"auditorias": auditorias, "incumplimientos_frecuentes": incumplimientos_frecuentes}
    os.makedirs(os.path.dirname(ruta_salida) or ".", exist_ok=True)
    with open(ruta_salida, "w", encoding="utf-8") as f:
        json.dump(salida, f, ensure_ascii=False, indent=2)

    con_tecnico = sum(1 for a in auditorias if a["recurso"])
    ult_aud = max((a["fecha_iso"] for a in auditorias if a["fecha_iso"]), default="")
    if base_ofsc.get("ultima_fecha") and ult_aud and base_ofsc["ultima_fecha"] < ult_aud:
        print(f"      AVISO: la Base OFSC llega hasta {base_ofsc['ultima_fecha']} pero hay auditorias hasta {ult_aud}: "
              f"las mas nuevas saldran sin tecnico hasta que actualices la Base OFSC.")
    print(f"OK -> {len(auditorias)} auditorias procesadas.")
    print(f"      {con_tecnico}/{len(auditorias)} con tecnico identificado (cruce OT + ID WO con Base OFSC).")
    print(f"      Guardado en {ruta_salida}")

    # Copia para el dashboard (Valeria, 17/09/2026, ver docstring del modulo
    # arriba) -- mismo contenido exacto, solo cambia la ruta para que quede
    # dentro de dashboard/ (lo unico que Render publica como sitio web).
    if ruta_salida_dashboard:
        os.makedirs(os.path.dirname(ruta_salida_dashboard) or ".", exist_ok=True)
        with open(ruta_salida_dashboard, "w", encoding="utf-8") as f:
            json.dump(salida, f, ensure_ascii=False, indent=2)
        print(f"      Copia para el dashboard guardada en {ruta_salida_dashboard}")


if __name__ == "__main__":
    p = argparse.ArgumentParser()
    p.add_argument("--formulario", required=True, help="Ruta a Formulario Auditoria.xlsx")
    p.add_argument("--ofsc", default=None, help="Ruta a Base_OFSC.xlsx (opcional, para el nombre del tecnico -- cobertura historica)")
    p.add_argument("--mapa-tecnicos", default=None,
                    help="Ruta al mapa OT->tecnico acumulado automaticamente por el scraper (07/09/2026). "
                         "Si existe, sus datos ganan sobre --ofsc para las OT que aparezcan en ambos.")
    p.add_argument("--salida", default="data/output/formulario_auditoria.json")
    p.add_argument("--salida-dashboard", default="dashboard/data/formulario_auditoria.json",
                    help="Copia identica dentro de dashboard/ (17/09/2026) -- es la unica carpeta que "
                         "Render publica como sitio web, asi que el dashboard lee de aqui. Pasa '' "
                         "(vacio) para desactivar esta copia.")
    p.add_argument("--wo-especialista", default=None,
                    help="Export del Power BI (columnas 'ID WO' y 'Especialista') para tomar el tecnico por "
                         "ID WO en vez de por OT (29/09/2026). Opcional.")
    args = p.parse_args()
    procesar(args.formulario, args.ofsc, args.salida, args.mapa_tecnicos, args.salida_dashboard or None,
             args.wo_especialista)
