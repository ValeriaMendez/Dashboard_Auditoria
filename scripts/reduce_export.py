#!/usr/bin/env python3
"""
reduce_export.py
-----------------
Reduce el export completo de OFSC (Oracle Field Service Cloud, ~550+ columnas)
al formato "reducido" (11 columnas) que usa el motor de asignación.

OJO: Valeria ya tiene un script propio (generar_reducido.py) que hace esto
mismo desde hace tiempo. Este script es un reemplazo pensado para correr
en el servidor (Render) después de que el scraper descargue el export
completo, sin depender de su laptop.

Criterio de filtrado (confirmado por Valeria, 31/08/2026):
  - NO se filtra por "Estado de actividad" -- se incluyen TODAS las
    actividades del export tal como vienen, sin importar su estado
    (pendiente, iniciada, finalizada, etc.). Si en algun momento se
    necesita volver a filtrar por estado, usar --estado.
  - "Coordenadas" se arma como "Coordenada Y,Coordenada X" (lat,lon).
  - No se filtra por "Recurso" (en el ejemplo solo habia CALIDAD_CAMPO).
    Si el export real trae varios equipos/recursos y solo uno debe
    auditarse, pasalo con --recurso.
  - Se descartan filas de prueba (columna "Nombre" que empieza con
    "PRUEBA", sin distinguir mayusculas/minusculas) -- se ven en los
    exports como actividades ficticias de testing, no clientes reales.
    Si esto no es correcto, avisar para quitar el filtro.
  - Duplicados por cliente (confirmado por Valeria, 31/08/2026): cuando el
    mismo cliente ("Nombre") aparece 2 o mas veces y AL MENOS una de esas
    filas esta "cancelada" y OTRA no, se descarta la(s) cancelada(s) y se
    conserva la(s) que sigue viva -- es el mismo cliente reagendado con
    otra Orden de Trabajo. Si todas las filas de ese cliente estan
    canceladas, o ninguna lo esta (ej. dos visitas AM/PM legitimas), no se
    toca nada.
  - Especialista Tecnico (Valeria, 31/08/2026): la columna "Recurso" del
    export completo trae, por cada actividad, el tecnico de OFSC asignado
    ese dia (ej. "ALFA_CASTRO VEGA LUIS MIGUEL") -- es un dato del dia,
    distinto del "Recurso" que se muestra en la pestana "Tecnicos
    auditados" (ese sale de Base_OFSC.xlsx, cruzado por OT, para
    auditorias ya realizadas). Se expone aqui como "Especialista Tecnico".
  - Grupo (Valeria, 31/08/2026): con --lista-et se cruza "Especialista
    Tecnico" contra la hoja "Lista" de Lista_ET_CALIDAD.xlsx (columnas
    "Apellidos y Nombres" / "Grupo": G1/G2/G3) y se agrega la columna
    "Grupo". El nombre en el export viene con prefijo "ALFA_" y a veces
    truncado (sin el segundo nombre), por eso el cruce es por PREFIJO
    normalizado (sin tildes, mayusculas), no por igualdad exacta -- ej.
    "ALFA_GARCIA TORRES HUGO" hace match con "GARCIA TORRES HUGO
    DANIEL" de la lista. Si no hay match, o no se pasa --lista-et, el
    Grupo queda vacio para esa fila (no rompe el resto del pipeline).
    Este Grupo es lo que usa assign_auditors.py para priorizar G2/G3.
  - Tipo de actividad -- solo instalaciones (Valeria, 07/09/2026): el
    export siempre trae una columna "Tipo de actividad.1" con el tipo real
    de la actividad (ej. "Instalación-Hogar-Fibra", "Instalación-GPON-
    Completa", "Reparación-Hogar-Fibra") -- "Tipo de actividad" (sin .1)
    solo dice "Normal" para todo, no sirve para esto. Por defecto se
    descartan las filas cuyo "Tipo de actividad.1" NO contenga la palabra
    "instalacion" (sin tildes, insensible a mayusculas) -- ej. se
    descartan las "Reparación-Hogar-Fibra". Si la columna no existe en el
    export (formato viejo), no se aplica ningun filtro y se avisa por
    consola. Usar --incluir-otros-tipos para desactivar este filtro.
  - Exclusion manual de OT puntuales (Valeria, 07/09/2026): --excluir-ot
    permite sacar una o mas Ordenes de Trabajo especificas de la corrida
    de un dia (separadas por coma), para casos puntuales que Valeria pide
    excluir a mano (ej. "la orden de los olivos, no la consideres").
  - Propietario de Red (Valeria, 09/09/2026): solo se auditan
    instalaciones sobre red WINET -- se descarta todo lo que no sea WINET
    (ej. la propia) por la columna 'Propietario de Red'. Usar
    --incluir-otros-propietarios para desactivar esto.
  - GPON: se probo un filtro por 'Recurso' conteniendo "GPON" (09/09/2026)
    para sacar el sub-bucket "GPON" de CALIDAD_CAMPO, pero Valeria pidio
    (09/09/2026, mismo dia) NO filtrar por Recurso -- se quito
    (filtrar_excluir_gpon queda sin usar, no se llama desde main()). El
    filtro de "Propietario de Red" de arriba es el que queda vigente.

Uso:
    python scripts/reduce_export.py \
        --entrada export_completo_del_dia.xlsx \
        --salida data/output/reducido_2026-08-31.xlsx \
        --lista-et data/input/Lista_ET_CALIDAD.xlsx \
        [--recurso CALIDAD_CAMPO] [--estado pendiente,iniciada] \
        [--incluir-otros-tipos] [--excluir-ot 100000001,100000002]
"""
from __future__ import annotations

import argparse
import re
import unicodedata
from pathlib import Path

import pandas as pd

GRUPOS_VALIDOS = {"G1", "G2", "G3"}


def _normalizar_nombre(s: str) -> str:
    s = str(s).strip().upper()
    s = unicodedata.normalize("NFKD", s)
    s = "".join(c for c in s if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", s)


def cargar_lista_et(ruta: str | None) -> pd.DataFrame | None:
    if not ruta:
        return None
    lista = pd.read_excel(ruta, sheet_name="Lista", engine="openpyxl")
    lista["_norm"] = lista["Apellidos y Nombres"].map(_normalizar_nombre)
    return lista


def resolver_grupo(especialista, lista_et: pd.DataFrame | None) -> str:
    """Cruza el especialista tecnico del export contra la Lista ET CALIDAD por
    TOKENS (palabras), no por prefijo: el nombre del export a veces viene
    truncado ('ALFA_GARCIA TORRES HUGO' vs. lista 'GARCIA TORRES
    HUGO DANIEL' -- prefijo funciona) y a veces viene en un formato mas corto
    y con las palabras reordenadas (visto por primera vez 01/09/2026:
    'Muñoz pedro' = apellido paterno + nombre, sin apellido materno, vs.
    lista 'MUÑOZ RIOS PEDRO' -- un prefijo NO matchea porque 'PEDRO' no es
    la 2da palabra). Separando en palabras y pidiendo que TODAS las palabras
    del export esten presentes en el nombre de la lista (sin importar orden)
    cubre ambos formatos. Sin match, o mas de una fila matchea (ambiguo) ->
    Grupo vacio, no rompe el resto del pipeline."""
    if lista_et is None or not isinstance(especialista, str) or not especialista.strip():
        return ""
    limpio = re.sub(r"^ALFA[_ ]*", "", _normalizar_nombre(especialista)).strip()
    if not limpio:
        return ""
    tokens = set(limpio.split())
    if not tokens:
        return ""
    match = lista_et[lista_et["_norm"].apply(lambda n: tokens.issubset(set(n.split())))]
    if len(match) != 1:
        return ""
    return str(match.iloc[0]["Grupo"]).strip()


def normalizar_columna_especialista(df: pd.DataFrame) -> pd.DataFrame:
    """El export de OFSC ha usado dos nombres distintos para la columna del
    tecnico asignado ese dia: 'Recurso' (formato historico) y 'Especialista'
    (formato nuevo, visto por primera vez 01/09/2026). Si 'Recurso' no esta
    pero 'Especialista' si, se renombra para que el resto del pipeline
    (COL_MAP, --recurso, etc.) no tenga que saber cual vino."""
    if "Recurso" not in df.columns and "Especialista" in df.columns:
        df = df.rename(columns={"Especialista": "Recurso"})
    return df


COL_MAP = {
    "Nombre": "Nombre",
    "Dirección": "Dirección",
    "Intervalo de tiempo": "Intervalo de tiempo",
    "Orden de trabajo": "Orden de trabajo",
    "Producto/Plan contratado": "Producto/Plan contratado",
    "Distrito": "Distrito",
    "Estado de actividad": "Estado de actividad",
    "Recurso": "Especialista Técnico",
}


def filtrar_solo_instalacion(df: pd.DataFrame) -> pd.DataFrame:
    """Descarta filas cuyo 'Tipo de actividad.1' no contenga 'instalacion'
    (ej. 'Reparación-Hogar-Fibra'). Si la columna no existe (export de
    formato viejo), no filtra nada y avisa."""
    col = "Tipo de actividad.1" if "Tipo de actividad.1" in df.columns else None
    if col is None:
        print("  (aviso: no se encontró la columna 'Tipo de actividad.1' -- no se filtró por tipo de actividad)")
        return df
    es_instalacion = df[col].map(_normalizar_nombre).str.contains("INSTALACION", na=False)
    descartadas = (~es_instalacion).sum()
    if descartadas:
        tipos = df.loc[~es_instalacion, col].astype(str).str.strip().unique()
        print(f"  (se descartaron {descartadas} fila(s) que no son instalación -- tipo(s): {', '.join(tipos)})")
    return df[es_instalacion]


def filtrar_excluir_gpon(df: pd.DataFrame) -> pd.DataFrame:
    """Descarta filas del sub-bucket "GPON" (pedido de Valeria, 09/09/2026:
    dentro de CALIDAD_CAMPO ya no se auditan las de ahí, solo "Norte" y
    "Sur").

    OJO -- el árbol de carteras/buckets de OFSC no viaja como columna en el
    export, así que no se puede filtrar por bucket directamente. Confirmado
    con captura real de la consola de despacho (09/09/2026): NO es por
    'Tipo de actividad.1' (las 3 sub-carteras traen igual
    'Instalación-Hogar-Fibra') -- es por la columna 'Recurso' (aquí ya
    renombrada a 'Recurso' por normalizar_columna_especialista): las colas
    de GPON tienen "GPON" metido en el propio nombre del recurso (ej.
    'BETA_PROV_ZONA_III_GPON_B2C', 'JLB_PROV_ZONA_VI_GPON_B2C'), mientras
    que Norte/Sur traen técnicos con nombre de persona (ej.
    'ALFA_RUIZ SOTO MARIO ANDRES', 'BETA_DIAZ JOSE MANUEL'), sin
    "GPON". Una actividad SIN técnico asignado todavía (Recurso =
    'CALIDAD_CAMPO' a secas, antes de las 6pm) no se puede clasificar todavía
    -- se deja pasar tal cual, igual que antes de este filtro."""
    col = "Recurso" if "Recurso" in df.columns else None
    if col is None:
        print("  (aviso: no se encontró la columna 'Recurso' -- no se pudo excluir GPON)")
        return df
    es_gpon = df[col].map(_normalizar_nombre).str.contains("GPON", na=False)
    if es_gpon.any():
        recursos = df.loc[es_gpon, col].astype(str).str.strip().unique()
        print(f"  (se descartaron {es_gpon.sum()} fila(s) del bucket GPON -- recurso(s): {', '.join(recursos)})")
    return df[~es_gpon]


def filtrar_solo_winet(df: pd.DataFrame) -> pd.DataFrame:
    """Descarta filas cuyo 'Propietario de Red' no sea WINET (pedido de
    Valeria, 09/09/2026: solo se auditan instalaciones sobre red de WINET,
    no las de red propia).

    Si la columna no existe en el export (formato viejo, o si el nombre
    exacto de la columna resulta ser otro), no filtra nada y avisa -- igual
    que el resto de filtros de este script -- para no descartar todo por
    error si el nombre de columna no calza exacto."""
    col = "Propietario de Red" if "Propietario de Red" in df.columns else None
    if col is None:
        print("  (aviso: no se encontró la columna 'Propietario de Red' -- no se filtró por propietario)")
        return df
    es_winet = df[col].map(_normalizar_nombre).str.contains("WINET", na=False)
    descartadas = (~es_winet).sum()
    if descartadas:
        propietarios = df.loc[~es_winet, col].astype(str).str.strip().unique()
        print(f"  (se descartaron {descartadas} fila(s) que no son de red WINET -- propietario(s): {', '.join(propietarios)})")
    return df[es_winet]


def excluir_ordenes_trabajo(df: pd.DataFrame, ots: list[str]) -> pd.DataFrame:
    """Descarta filas cuya 'Orden de trabajo' esté en la lista dada (exclusión
    manual puntual pedida por Valeria, ej. una OT específica que no se debe
    considerar ese día)."""
    if not ots:
        return df
    ots_norm = {str(o).strip() for o in ots}
    col_ot = df["Orden de trabajo"].astype(str).str.strip()
    excluir = col_ot.isin(ots_norm)
    if excluir.any():
        print(f"  (se excluyeron {excluir.sum()} fila(s) por OT pedida a mano: {', '.join(sorted(ots_norm))})")
    return df[~excluir]


def resolver_duplicados_cancelados(df: pd.DataFrame) -> pd.DataFrame:
    """Mismo cliente (mismo 'Nombre') aparece mas de una vez: si alguna de
    esas filas esta 'cancelada' y hay al menos otra que NO lo esta, se
    descartan las canceladas y se conserva el resto (mismo cliente
    reagendado). Si todas estan canceladas, o ninguna lo esta, no se toca."""
    estado = df["Estado de actividad"].astype(str).str.strip().str.lower()
    es_cancelada = estado == "cancelada"
    cuenta_por_cliente = df.groupby("Nombre")["Nombre"].transform("size")
    tiene_alguna_viva = (~es_cancelada).groupby(df["Nombre"]).transform("any")

    descartar = (cuenta_por_cliente > 1) & es_cancelada & tiene_alguna_viva
    if descartar.any():
        clientes = df.loc[descartar, "Nombre"].astype(str).str.strip().unique()
        print(
            f"  (se descartaron {descartar.sum()} fila(s) cancelada(s) con otra actividad viva "
            f"del mismo cliente: {', '.join(clientes)})"
        )
    return df[~descartar]


def main():
    ap = argparse.ArgumentParser(description="Reduce el export completo de OFSC al formato reducido.")
    ap.add_argument("--entrada", required=True)
    ap.add_argument("--salida", required=True)
    ap.add_argument("--recurso", default=None, help="Filtra por columna 'Recurso' (opcional)")
    ap.add_argument(
        "--estado",
        default=None,
        help="Filtra por 'Estado de actividad' (opcional, lista separada por comas, ej. pendiente,iniciada). "
        "Por defecto NO se filtra por estado -- se incluyen todas.",
    )
    ap.add_argument(
        "--incluir-prueba",
        action="store_true",
        help="No descartar filas cuyo 'Nombre' empiece con 'PRUEBA' (por defecto SI se descartan).",
    )
    ap.add_argument("--hoja", default=None, help="Nombre de la hoja a leer (por defecto, la primera)")
    ap.add_argument(
        "--lista-et",
        default=None,
        help="Ruta a Lista_ET_CALIDAD.xlsx (hoja 'Lista', columnas 'Apellidos y Nombres'/'Grupo'). "
        "Si se pasa, agrega la columna 'Grupo' (G1/G2/G3) cruzando por 'Especialista Técnico'.",
    )
    ap.add_argument(
        "--incluir-otros-tipos",
        action="store_true",
        help="No descartar filas cuyo 'Tipo de actividad.1' no sea de instalación "
        "(por defecto SI se descartan, ej. 'Reparación-Hogar-Fibra').",
    )
    ap.add_argument(
        "--excluir-ot",
        default=None,
        help="Orden(es) de trabajo a excluir a mano, separadas por coma (ej. 100000001,100000002).",
    )
    ap.add_argument(
        "--incluir-otros-propietarios",
        action="store_true",
        help="No descartar instalaciones cuyo 'Propietario de Red' no sea WINET (por defecto SI se "
        "descartan desde el 09/09/2026 -- ver filtrar_solo_winet).",
    )
    args = ap.parse_args()

    df = pd.read_excel(args.entrada, sheet_name=args.hoja or 0, engine="openpyxl")
    df = normalizar_columna_especialista(df)
    lista_et = cargar_lista_et(args.lista_et)

    faltantes = [c for c in list(COL_MAP) + ["Estado de actividad", "Coordenada X", "Coordenada Y"] if c not in df.columns]
    if faltantes:
        raise ValueError(f"Al export completo le faltan columnas esperadas: {faltantes}")

    if args.recurso and "Recurso" in df.columns:
        df = df[df["Recurso"] == args.recurso]

    if args.estado:
        estados = {e.strip().lower() for e in args.estado.split(",") if e.strip()}
        df = df[df["Estado de actividad"].astype(str).str.strip().str.lower().isin(estados)]

    df = df.copy()

    if not args.incluir_prueba:
        antes = len(df)
        df = df[~df["Nombre"].astype(str).str.strip().str.upper().str.startswith("PRUEBA")]
        descartadas = antes - len(df)
        if descartadas:
            print(f"  (se descartaron {descartadas} fila(s) de prueba -- Nombre empieza con 'PRUEBA')")

    df = resolver_duplicados_cancelados(df)

    if not args.incluir_otros_tipos:
        df = filtrar_solo_instalacion(df)

    # 09/09/2026: se probo filtrar por 'Recurso' conteniendo "GPON" para
    # sacar ese sub-bucket, pero Valeria pidio no filtrar por Recurso -- se
    # quito la llamada (queda solo el filtro de Propietario de Red = WINET
    # de abajo, que Valeria confirmo que se queda).

    if not args.incluir_otros_propietarios:
        df = filtrar_solo_winet(df)

    if args.excluir_ot:
        ots = [o.strip() for o in args.excluir_ot.split(",") if o.strip()]
        df = excluir_ordenes_trabajo(df, ots)

    salida = pd.DataFrame()
    for col_origen, col_destino in COL_MAP.items():
        salida[col_destino] = df[col_origen]

    salida["Coordenadas"] = (
        df["Coordenada Y"].astype(str).str.strip() + "," + df["Coordenada X"].astype(str).str.strip()
    )
    salida["Auditor"] = ""
    salida["Grupo"] = salida["Especialista Técnico"].apply(lambda e: resolver_grupo(e, lista_et))

    if lista_et is not None:
        con_especialista = salida["Especialista Técnico"].astype(str).str.strip().astype(bool)
        sin_grupo = con_especialista & (salida["Grupo"] == "")
        if sin_grupo.any():
            faltantes_et = salida.loc[sin_grupo, "Especialista Técnico"].unique()
            print(f"  (aviso: {sin_grupo.sum()} fila(s) con Especialista Técnico sin match en Lista_ET_CALIDAD: {', '.join(faltantes_et)})")

    # Reordena: igual que el 'reducido' original (8 columnas) + "Estado de
    # actividad" -- lo necesita assign_auditors.py para nunca asignar una
    # actividad cancelada, aunque siga apareciendo en la lista -- + "Especialista
    # Tecnico" (columna "Recurso" del export completo) + "Grupo" (cruce con
    # Lista_ET_CALIDAD.xlsx, usado para priorizar G2/G3 en la asignación).
    salida = salida[[
        "Nombre", "Dirección", "Intervalo de tiempo", "Orden de trabajo",
        "Producto/Plan contratado", "Coordenadas", "Distrito", "Auditor",
        "Estado de actividad", "Especialista Técnico", "Grupo",
    ]]

    salida_path = Path(args.salida)
    salida_path.parent.mkdir(parents=True, exist_ok=True)
    salida.to_excel(salida_path, index=False)
    print(f"OK -> {salida_path} ({len(salida)} filas)")


if __name__ == "__main__":
    main()
