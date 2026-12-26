# -*- coding: utf-8 -*-
import sys
import io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

"""
generar_informes.py  v3
=======================
Genera informes .docx de auditoria siguiendo el formato del
Informe_Auditoria_v2.docx:
  - Cabecera con logo/numero de orden
  - Tabla de datos generales
  - Banner resultado (verde/rojo)
  - Alerta de descalificacion por critico
  - Tabla resumen de modulos con fotos
  - Detalle por modulo: hallazgos elaborados + grilla de fotos
  - Tabla de conclusiones y acciones con plazos
  - Bloque de firmas
"""

import re, os, argparse
from datetime import datetime
from collections import defaultdict

import warnings
warnings.filterwarnings("ignore", category=FutureWarning)
warnings.filterwarnings("ignore", category=DeprecationWarning)
import pandas as pd
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

try:
    import requests
    REQUESTS_AVAILABLE = True
except ImportError:
    REQUESTS_AVAILABLE = False

# =====================================================================
# RUTAS POR DEFECTO
# =====================================================================
# Ya no se usa un archivo intermedio "corregido.xlsx": este script lee
# directamente el Excel que genera el Forms (Formulario Auditoria.xlsx).
# La normalizacion de encabezados (tildes, espacios, columnas duplicadas
# por edicion del formulario) se hace en memoria, ver normalizar_columnas().
ARCHIVO_ENTRADA_DEFAULT = r"C:\Users\usuario\OneDrive\Base_Auditor\Formulario Auditoria.xlsx"
CARPETA_SALIDA_DEFAULT  = r"C:\Users\usuario\OneDrive\1_QA\Auditoria\Informes"
CARPETA_FOTOS_DEFAULT   = r"C:\Users\usuario\OneDrive\1_QA\Auditoria\temp\fotos"

# Carpeta local sincronizada (acceso directo de OneDrive) que refleja la
# biblioteca de SharePoint donde Forms guarda las evidencias. Si esta
# configurada, el script lee las fotos DIRECTO DEL DISCO en vez de
# descargarlas por HTTP (evita problemas de autenticacion SSPI/OAuth).
# Ajusta esta ruta a como te haya quedado tras "Anadir acceso directo a
# Mis archivos" sobre la carpeta "Formulario Auditoria" del sitio QA.
CARPETA_EVIDENCIAS_LOCAL = r"C:\Users\usuario\OneDrive\QA - Formulario Auditoria"

# Prefijo de la URL de SharePoint que hay que quitar para obtener la ruta
# relativa dentro de esa biblioteca (todo lo que va ANTES de "Formulario
# Auditoria/" en las URLs que trae el Excel).
PREFIJO_URL_SHAREPOINT = "/sites/QA/Documentos compartidos/Apps/Microsoft Forms/Formulario Auditoria"

# Logo que se muestra en la cabecera del informe. Coloca el archivo
# "logo_empresa.png" en esta misma carpeta (junto al script); si no existe,
# el informe cae de vuelta al texto "DASHBOARD DE AUDITORÍA".
LOGO_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "logo_empresa.png")

def _base_columna(col):
    """Normaliza un encabezado para poder comparar/fusionar duplicados:
    quita saltos de linea, nbsp (\\xa0) y espacios repetidos. NO quita
    numeros (a diferencia de la version vieja): las columnas de evidencia
    'Adjuntar evidencia (*)1', '(*)2'... son legitimamente distintas."""
    col = str(col)
    col = col.replace('\n', ' ').replace('\xa0', ' ')
    col = re.sub(r'\s+', ' ', col).strip()
    col = re.sub(r'\.\d+$', '', col)  # solo sufijo ".N" real de pandas
    return col

def _quitar_tildes(texto):
    reemplazos = {'á':'a','é':'e','í':'i','ó':'o','ú':'u',
                  'Á':'A','É':'E','Í':'I','Ó':'O','Ú':'U',
                  'ü':'u','Ü':'U','ñ':'n','Ñ':'N'}
    for k, v in reemplazos.items():
        texto = texto.replace(k, v)
    return texto

def normalizar_columnas(df):
    """Version en memoria de lo que hacia normalizar_excel.py: fusiona
    columnas que son el mismo encabezado repetido por edicion del form
    (ej. con/sin nbsp) y quita tildes para consistencia con el resto del
    script. No crea archivo ni tabla de Excel -- ya no hace falta, Power
    Automate ahora lee la tabla OfficeForms.Table directo del Forms.

    OJO: las columnas 'Adjuntar evidencia...' y 'Detalle del
    incumplimiento...' se dejan SIN fusionar. Forms reutiliza el mismo
    sufijo numerico para preguntas distintas en tandas diferentes del
    formulario (ej. hay una 'Detalle...6' para la pregunta 11 y otra
    'Detalle...6', totalmente distinta, para la pregunta 34), y solo se
    distinguen entre si por un espacio no separable (nbsp) invisible. Si
    se fusionaran por nombre normalizado, columnas de preguntas distintas
    quedarian mezcladas. Como estas columnas ya se identifican por
    POSICION (ver build_foto_col_map), no necesitan fusionarse."""
    columnas_base = {}
    for col in df.columns:
        if RE_FOTO.search(str(col)) or RE_DETALLE.search(str(col)):
            continue
        base = _base_columna(col)
        columnas_base.setdefault(base, []).append(col)

    columnas_finales = {}
    emitidas = set()
    for col in df.columns:
        if RE_FOTO.search(str(col)) or RE_DETALLE.search(str(col)):
            # Solo se quitan tildes; se conserva el espacio tal cual (nbsp
            # o normal) para que dos columnas que solo difieren en eso NO
            # terminen con el mismo nombre final.
            columnas_finales[_quitar_tildes(str(col))] = df[col]
            continue
        base = _base_columna(col)
        if base in emitidas:
            continue
        emitidas.add(base)
        cols = columnas_base[base]
        nombre_final = _quitar_tildes(base)
        if len(cols) == 1:
            columnas_finales[nombre_final] = df[cols[0]]
        else:
            columnas_finales[nombre_final] = df[cols].bfill(axis=1).iloc[:, 0].infer_objects(copy=False)
    df2 = pd.DataFrame(columnas_finales)
    return df2

# El Formulario Auditoria.xlsx tiene 2 hojas desde el 01/09/2026: "Data"
# (respuestas viejas, numeracion 1-38) y "Data1" (respuestas nuevas desde
# que se agrego la pregunta 18 "uso correcto del arnes", numeracion 1-39).
# Ver la nota sobre MODULOS/CRITICAS mas arriba.
RE_NUM_PREGUNTA = re.compile(r"^(\d+)(\.\s.*)$")

def renumerar_formulario_v1(df):
    """Convierte las columnas de pregunta de la hoja VIEJA ('Data', numeracion
    1-38) a la numeracion NUEVA ('Data1', 1-39): deja 1-17 igual y corre 18
    en adelante +1, dejando un hueco en la pregunta 18 (la pregunta nueva,
    que esta hoja vieja nunca tuvo -- queda sin columna, y se trata como
    'No Aplica' al calcular, ver score_pregunta). Aplicar UNA sola vez,
    solo sobre la hoja 'Data', antes de normalizar_columnas()."""
    columnas_nuevas = {}
    for col in df.columns:
        m = RE_NUM_PREGUNTA.match(str(col))
        if m and not RE_FOTO.search(str(col)) and not RE_DETALLE.search(str(col)):
            n = int(m.group(1))
            if n >= 18:
                col_nueva = f"{n+1}{m.group(2)}"
                columnas_nuevas[col] = col_nueva
                continue
        columnas_nuevas[col] = col
    return df.rename(columns=columnas_nuevas)

def leer_formulario_completo(ruta_formulario):
    """Lee el Formulario Auditoria.xlsx completo: junta la hoja 'Data'
    (numeracion vieja, renumerada con renumerar_formulario_v1) con 'Data1'
    (numeracion nueva) si existe, o solo 'Data' si el archivo todavia no
    tiene la hoja nueva (formularios viejos, antes del 01/09/2026). Ambas
    se normalizan (tildes/espacios) ANTES de concatenar para que las
    columnas de la misma pregunta queden con el mismo nombre exacto y se
    alineen bien en el pd.concat (si no, cada hoja quedaria en columnas
    separadas y las preguntas se verian como si nunca se hubieran
    respondido en la otra hoja)."""
    # Nombres de columna que cambiaron de "Data" a "Data1" (mismo dato,
    # Forms solo le cambio may/minuscula o la palabra exacta al editar el
    # formulario) -- se armonizan al nombre de "Data" para que pd.concat
    # las junte en una sola columna en vez de dejar 2 columnas separadas
    # con huecos. "DNI del Cliente"/"Documento del Cliente" NO se armoniza
    # a proposito: no se sabe si es el mismo campo ampliado (DNI ->
    # cualquier documento) o un campo distinto, y ninguno de los 2 se usa
    # hoy en el calculo del dashboard -- se dejan como estan.
    RENOMBRES_ARMONIZAR = {
        "Orden de Trabajo": "Orden de trabajo",
        "ID": "Id",
    }
    xls = pd.ExcelFile(ruta_formulario)
    hojas = xls.sheet_names
    partes = []
    if "Data" in hojas:
        d0 = pd.read_excel(xls, sheet_name="Data")
        d0 = renumerar_formulario_v1(d0)
        d0 = normalizar_columnas(d0)
        partes.append(d0)
    if "Data1" in hojas:
        d1 = pd.read_excel(xls, sheet_name="Data1")
        d1 = normalizar_columnas(d1)
        d1 = d1.rename(columns=RENOMBRES_ARMONIZAR)
        partes.append(d1)
    if not partes:
        # Formato desconocido -- se cae al comportamiento de siempre (una
        # sola hoja, la primera del archivo) para no romper si el Forms
        # cambia de nombre de hoja otra vez.
        d0 = pd.read_excel(ruta_formulario)
        return normalizar_columnas(d0)
    return pd.concat(partes, ignore_index=True, sort=False)

# =====================================================================
# MODULOS Y PESOS
# =====================================================================
# NOTA (07/09/2026): desde el 01/09/2026 el Forms trae una pregunta nueva
# ("18. ¿El especialista hace uso correcto del arnes de seguridad?", junto a
# la ya existente "4. ¿El especialista cuenta con arnes de seguridad en
# trabajos de altura?" -- una es "lo tiene", la otra es "lo usa bien").
# Microsoft Forms, al cambiar la estructura de un formulario ya publicado,
# no reordena las respuestas viejas: las respuestas anteriores al cambio
# quedan en una hoja "Data" (38 preguntas, numeracion vieja) y las nuevas
# en una hoja "Data1" (39 preguntas, numeracion nueva) del mismo Excel.
# Confirmado con Valeria (07/09/2026): es un cambio real e intencional del
# checklist, la pregunta nueva es critica y va en el modulo de Seguridad
# (SST). Las filas que vienen de la hoja vieja "Data" se renumeran antes de
# procesarse (ver renumerar_formulario_v1()) para que ambas hojas usen la
# MISMA numeracion, la de "Data1" (1-39). Las auditorias viejas simplemente
# no tienen dato en la pregunta 18 (nueva) -- se tratan como "No Aplica"
# (ver score_pregunta), no les resta ni les suma nada.
#
# CORRECCION (Valeria, 28/09/2026): MODULOS/CRITICAS/ETIQUETAS_FOTO/
# RECOMENDACIONES de aqui abajo usan directamente el numero REAL de
# pregunta tal como aparece hoy en el Excel (hoja "Data1", 1-39) -- ya NO
# pasan por REMAP_PREGUNTA (ver esa seccion mas abajo, ahora vacia). Antes
# de esta fecha, estos diccionarios estaban escritos con una numeracion
# "interna" distinta (pensada para un orden de preguntas viejo, de antes
# del 01/09/2026) y REMAP_PREGUNTA se encargaba de traducir. Cuando se
# agrego la pregunta 18 el 01/09/2026, la traduccion de REMAP_PREGUNTA para
# las preguntas 17 en adelante quedo desactualizada (nunca se toco), y eso
# hizo que "critico" cayera en preguntas equivocadas -- confirmado
# comparando contra la infografia oficial "Hallazgos Criticos" de la empresa: en
# el dashboard aparecian como criticos hallazgos como "labores internas
# ordenadas", "etiquetado" o "puntualidad" (ninguno de los 8 puntos reales),
# mientras que preguntas que SI son criticas (escalera, documentacion
# vehicular, roseta, potencia NAP, velocidad/WiFi) casi nunca se marcaban.
# Se elimina esa capa de traduccion: ahora el numero de pregunta que usan
# estos diccionarios ES el numero real del Excel, sin intermediarios.
MODULOS = [
    {"id":1,"nombre":"Checklist Vehicular",        "emoji":"🚗","peso":10.0,
     "preguntas":[6,7,8,9,10,11,12],               "frio_aplica":[]},
    {"id":2,"nombre":"Checklist Herramientas",     "emoji":"🔧","peso":10.0,
     "preguntas":[5,13,14,15,36],                  "frio_aplica":[]},
    {"id":3,"nombre":"Checklist Seguridad (SST)",  "emoji":"🦺","peso":10.0,
     "preguntas":[1,2,3,4,18],                     "frio_aplica":[]},
    {"id":4,"nombre":"Checklist Lineamiento Externo","emoji":"🏗️","peso":25.0,
     "preguntas":[16,17,19,20,21,22],              "frio_aplica":[19,20,21,22]},
    {"id":5,"nombre":"Checklist Lineamiento Interno","emoji":"🏠","peso":25.0,
     "preguntas":[23,24,25,26,27,28,29,30,31,32,33,34],"frio_aplica":[23,24,25,26,27,28,32,33,34]},
    {"id":6,"nombre":"Checklist Trato al Cliente", "emoji":"🤝","peso":20.0,
     "preguntas":[35,37,38,39],                    "frio_aplica":[35,37,38,39]},
]

# Preguntas criticas — generan descalificacion automatica si No Cumple.
# Numeracion REAL del Excel actual (hoja "Data1", 1-39). Validado 28/09/2026
# contra la infografia oficial "Hallazgos Criticos" de la empresa, punto por
# punto (texto Y numero de pregunta coinciden exactamente con las 8):
#   4  = Arnes disponible para trabajos en altura
#   8  = Documentacion vehicular vigente
#   16 = Escalera correctamente asegurada
#   18 = Uso correcto del arnes de seguridad
#   25 = Cable drop / fibra separada de cables de energia
#   27 = Roseta segura, fija y con acabado estetico
#   30 = Perdida optica NAP-roseta <= 1.5 dB
#   34 = Velocidad contratada y cobertura WiFi validadas
# ACTUALIZACION (Valeria, 19/10/2026): la 8 (documentacion vehicular vigente)
# ya NO es critica -- quedan 7 hallazgos criticos.
CRITICAS = {4,16,18,25,27,30,34}

TIPO_FRIO  = "Auditoria en frio"
CUMPLE     = "Cumple"
NO_CUMPLE  = "No Cumple"
NO_APLICA  = "No Aplica"

# Etiquetas cortas por pregunta para las grillas de fotos
# (numeracion REAL del Excel actual, "Data1" 1-39 -- ver nota 28/09/2026 arriba)
ETIQUETAS_FOTO = {
    1:"Registro OFSC", 2:"EPPs completos",
    3:"ATS y PETAR", 4:"Arnes de seguridad (CRITICA)",
    5:"Equipos proteccion solar", 6:"Logotipos de la empresa en vehiculo",
    7:"Caracteristicas del vehiculo",
    8:"Documentacion vigente", 9:"Condiciones esteticas",
    10:"Luces, bocina y cinturones", 11:"Seguridad fisica (llantas, parabrisas)",
    12:"Accesorios de seguridad",
    13:"Herramientas generales", 14:"Kit de fibra optica",
    15:"Equipos y ferreteria", 16:"Escalera asegurada (CRITICA)",
    17:"Conos de seguridad y barras", 18:"Uso correcto del arnes (CRITICA)",
    19:"Acometida <= 120 metros",
    20:"Falso medio tramo", 21:"Templadores",
    22:"Area externa limpia", 23:"Anclaje en fachada",
    24:"Tendido interno F.O.", 25:"Cable drop sin ducto energia (CRITICA)",
    26:"Coordinacion ubicacion ONT/roseta", 27:"Instalacion de roseta (CRITICA)",
    28:"Etiquetado", 29:"Power Meter operativo",
    30:"Potencia NAP vs roseta (CRITICA)", 31:"Orden area interna",
    32:"Limpieza final interna", 33:"Acabado estetico",
    34:"Velocidad y cobertura WiFi (CRITICA)", 35:"Puntualidad",
    36:"Kit de limpieza", 37:"Identificacion con fotocheck",
    38:"Uniforme adecuado", 39:"Amabilidad y resolucion de dudas",
}

# Recomendaciones por pregunta (numeracion REAL del Excel actual, 1-39)
RECOMENDACIONES = {
    1: "Regularizar registro en OFSC antes de iniciar labores.",
    2: "Adquirir EPPs completos: casco, barbiquejo, botas, lentes. Capacitacion obligatoria.",
    3: "Completar ATS y PETAR antes de iniciar trabajo. Capacitacion en identificacion de riesgos.",
    4: "Adquirir arnes certificado. Suspender trabajos en altura hasta regularizar. Capacitacion obligatoria.",
    13:"Completar kit de herramientas antes de proxima visita.",
    14:"Completar kit de fibra (pinza, peladores, cortadora, power meter, visualizador, limpiador).",
    15:"Completar equipos y ferreteria requeridos.",
    16:"Verificar aseguramiento de escalera antes de ascender. Capacitacion en uso de escaleras.",
    17:"Usar conos y barras retractiles siempre. Verificar disponibilidad en vehiculo.",
    18:"Corregir el uso del arnes de seguridad (enganche, ajuste, punto de anclaje). Capacitacion obligatoria en trabajos de altura.",
    19:"Verificar rango de tendido externo antes de iniciar instalacion.",
    20:"Aplicar tecnica de falso medio tramo segun lineamiento. Reforzar capacitacion tecnica.",
    21:"Emplear templadores segun lineamiento. Verificar disponibilidad en vehiculo.",
    22:"Dejar area externa limpia y ordenada al finalizar. Protocolo de cierre de obra.",
    23:"Colocar anclaje con tarugos adecuados. Reforzar tecnica de instalacion.",
    24:"Revisar lineamiento de tendido interno de F.O. Reforzar capacitacion tecnica.",
    25:"Asegurar que cable drop no comparta ducto con cables de energia. Critico de seguridad.",
    26:"Coordinar previamente con cliente la ubicacion de equipos.",
    27:"Revisar lineamiento de instalacion de roseta. Verificar fijacion y acabado.",
    28:"Completar etiquetado de roseta, patch cord y equipos segun protocolo.",
    29:"Verificar operatividad de Power Meter antes de salir a campo.",
    30:"Validar diferencia de potencia NAP vs roseta. No debe superar 1.5 dB.",
    31:"Mantener area interna ordenada durante toda la instalacion.",
    32:"Retirar todos los residuos al finalizar la instalacion.",
    33:"Cuidar acabado estetico y no afectar infraestructura del cliente.",
    34:"Validar velocidad contratada y cobertura WiFi con el cliente al finalizar.",
    35:"Cumplir puntualmente con la hora programada. Notificar al cliente ante retrasos.",
    36:"Completar kit de limpieza antes de proxima visita.",
    37:"Identificarse siempre con fotocheck al llegar donde el cliente.",
    38:"Usar uniforme completo y en buen estado en toda visita.",
    39:"Mantener actitud amable y resolver todas las dudas del cliente.",
}

# =====================================================================
# REMAP DE NUMERACION
# =====================================================================
# HISTORICO -- ya NO se usa (Valeria, 28/09/2026). Este diccionario traducia
# "numero de pregunta en el Excel actual" -> "id interno" que usaban
# MODULOS/CRITICAS/ETIQUETAS_FOTO/RECOMENDACIONES, porque esos diccionarios
# estaban escritos pensando en un orden de preguntas viejo (Vehicular
# primero) distinto al orden real del Excel (SST primero). El problema: solo
# traducia las preguntas 1-16 -- de la 17 en adelante asumia que el numero
# del Excel YA coincidia con el id interno, algo que dejo de ser cierto el
# 01/09/2026 al agregarse la pregunta 18 nueva (todo se corrio un lugar).
# Eso causaba que "critico" cayera en la pregunta equivocada para gran parte
# del formulario (ver nota junto a CRITICAS mas arriba). Se resolvio de raiz
# reescribiendo esos diccionarios con la numeracion REAL del Excel
# directamente, asi que ya no hace falta traducir nada -- se deja este
# diccionario vacio (en vez de borrar remap_pid()/REMAP_PREGUNTA del todo,
# por si en el futuro el formulario se reordena otra vez y hace falta
# reactivar este mecanismo).
REMAP_PREGUNTA: dict[int, int] = {}

def remap_pid(n):
    """Traduce el numero de pregunta del Excel actual al id interno del script.
    Sin traduccion activa (REMAP_PREGUNTA vacio, ver nota arriba) -- devuelve
    el mismo numero que recibe."""
    return REMAP_PREGUNTA.get(n, n)

RE_FOTO = re.compile(r"Suba evidencia fotografica|evidencia fotografica|^adjunt\w* evidencia", re.IGNORECASE)
RE_DETALLE = re.compile(r"detalle del? incumpli", re.IGNORECASE)
# "del?" (con o sin "l") tolera tanto "detalle DEL incumplimiento" (hoja
# "Data", numeracion vieja) como "detalle DE incumplimiento" (hoja
# "Data1", numeracion nueva desde 01/09/2026) -- son la misma columna,
# Forms solo cambio la preposicion al editar el formulario.
RE_INST = re.compile(r"\.Instruccion$", re.IGNORECASE)
_IMG_CACHE = {}
_FOTO_COL_MAP = {}
_DETALLE_COL_MAP = {}
_MS_TOKEN = os.environ.get("MS_GRAPH_TOKEN", "")

# =====================================================================
# COLORES
# =====================================================================
C_BLUE    = RGBColor(0x00, 0x5B, 0xB5)
C_DARK    = RGBColor(0x00, 0x3F, 0x88)
C_RED     = RGBColor(0xC0, 0x00, 0x00)
C_GREEN   = RGBColor(0x2E, 0x7D, 0x10)
C_AMBER   = RGBColor(0xBF, 0x8F, 0x00)
C_WHITE   = RGBColor(0xFF, 0xFF, 0xFF)
C_GRAY    = RGBColor(0x40, 0x40, 0x40)
C_LGRAY   = RGBColor(0xF2, 0xF2, 0xF2)

# =====================================================================
# HELPERS DOCX
# =====================================================================
def set_cell_bg(cell, hex6):
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd  = OxmlElement("w:shd")
    shd.set(qn("w:val"),   "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"),  hex6)
    tcPr.append(shd)

def set_cell_borders(cell, color="CCCCCC", size="4", sides="all"):
    tc    = cell._tc
    tcPr  = tc.get_or_add_tcPr()
    tcBdr = OxmlElement("w:tcBorders")
    for s in ["top","bottom","left","right"]:
        el = OxmlElement(f"w:{s}")
        el.set(qn("w:val"),   "single" if sides == "all" else "none")
        el.set(qn("w:sz"),    size)
        el.set(qn("w:color"), color)
        tcBdr.append(el)
    tcPr.append(tcBdr)

def set_cell_margins(cell, top=100, bottom=100, left=100, right=100):
    """Margenes internos de celda en twentieths de punto (100 ~ 0.18cm)."""
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    mar  = OxmlElement("w:tcMar")
    for side, val in (("top",top),("bottom",bottom),("left",left),("right",right)):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tcPr.append(mar)

def run(para, text, bold=False, italic=False, color=None, pt=None):
    r = para.add_run(text)
    r.bold   = bold
    r.italic = italic
    if color: r.font.color.rgb = color
    if pt:    r.font.size = Pt(pt)
    return r

def heading(doc, text, lvl=1, color=C_DARK):
    p = doc.add_paragraph()
    p.style = doc.styles["Normal"]
    r = p.add_run(text)
    r.bold = True
    r.font.color.rgb = color
    r.font.size = Pt(13 if lvl==1 else 11)
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after  = Pt(4)
    pPr  = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bot  = OxmlElement("w:bottom")
    bot.set(qn("w:val"),   "single")
    bot.set(qn("w:sz"),    "6")
    r2,g2,b2 = int(color[0]),int(color[1]),int(color[2])
    bot.set(qn("w:color"), "%02X%02X%02X"%(r2,g2,b2))
    pBdr.append(bot)
    pPr.append(pBdr)
    return p

def simple_table(doc, headers, rows, widths_cm):
    t = doc.add_table(rows=1+len(rows), cols=len(headers))
    t.style     = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.LEFT
    # header row
    hr = t.rows[0]
    for i,h in enumerate(headers):
        c = hr.cells[i]
        set_cell_bg(c,"003F88")
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run(p, h, bold=True, color=C_WHITE, pt=9)
    # data rows
    for ri, rd in enumerate(rows):
        rr = t.rows[ri+1]
        bg = "F2F2F2" if ri%2==0 else "FFFFFF"
        for ci, val in enumerate(rd):
            c = rr.cells[ci]
            set_cell_bg(c, bg)
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            txt = str(val) if val is not None else ""
            col = C_RED if txt==NO_CUMPLE else (C_GREEN if txt==CUMPLE else None)
            run(p, txt, pt=9, color=col)
    # widths
    if widths_cm:
        for rr in t.rows:
            for i,w in enumerate(widths_cm):
                rr.cells[i].width = Cm(w)
    return t

# =====================================================================
# FOTOS
# =====================================================================
def build_foto_col_map(df_columns):
    """
    Las columnas de foto (p.ej. 'Adjuntar evidencia (*)3') y de detalle
    ('Detalle del incumplimiento...') NO llevan el numero de la pregunta
    en su nombre -- Forms les pone a todas el mismo texto generico. Se
    identifican por POSICION: la primera columna de cada tipo que aparece
    despues de una columna de pregunta ('N. ...') le pertenece a esa
    pregunta.
    """
    global _FOTO_COL_MAP, _DETALLE_COL_MAP
    _FOTO_COL_MAP = {}
    _DETALLE_COL_MAP = {}
    pid_actual = None
    for col in df_columns:
        m = re.match(r"^(\d+)\.\s", col)
        if m:
            pid_actual = remap_pid(int(m.group(1)))
            continue
        if pid_actual is None:
            continue
        if RE_FOTO.search(col):
            _FOTO_COL_MAP.setdefault(pid_actual, col)
        elif RE_DETALLE.search(col):
            _DETALLE_COL_MAP.setdefault(pid_actual, col)

_FOTO_DEBUG_MOSTRADO = set()

def _primera_url(valor):
    """Las celdas de evidencia pueden traer varias URLs separadas por '; '
    cuando la pregunta permite mas de un archivo. Nos quedamos con la primera."""
    if not valor:
        return None
    partes = str(valor).split(";")
    primera = partes[0].strip()
    return primera or None

def resolver_ruta_local(url):
    """Convierte una URL de evidencia de SharePoint en la ruta local del
    acceso directo sincronizado (CARPETA_EVIDENCIAS_LOCAL), si esta
    configurado. Devuelve None si no aplica o el archivo no existe."""
    if not url or not CARPETA_EVIDENCIAS_LOCAL:
        return None
    from urllib.parse import urlparse, unquote
    try:
        path = unquote(urlparse(url).path)  # ej: /sites/QA/Documentos compartidos/.../archivo.jpg
    except Exception:
        return None
    if PREFIJO_URL_SHAREPOINT not in path:
        return None
    resto = path.split(PREFIJO_URL_SHAREPOINT, 1)[1].lstrip("/\\")
    ruta = os.path.join(CARPETA_EVIDENCIAS_LOCAL, *resto.split("/"))
    return ruta if os.path.exists(ruta) else None

def descargar_imagen(url):
    if not url or not str(url).startswith("http"):
        return None
    url = _primera_url(url)
    if not url or not url.startswith("http"):
        return None
    if url in _IMG_CACHE:
        return _IMG_CACHE[url]
    # Intento 0: archivo local (acceso directo de OneDrive sincronizado)
    ruta_local = resolver_ruta_local(url)
    if ruta_local:
        try:
            with open(ruta_local, "rb") as f:
                data = f.read()
            _IMG_CACHE[url] = data
            return data
        except Exception:
            pass
    if not REQUESTS_AVAILABLE:
        if "sin_requests" not in _FOTO_DEBUG_MOSTRADO:
            print("  [FOTOS] El paquete 'requests' no esta instalado -> pip install requests --break-system-packages")
            _FOTO_DEBUG_MOSTRADO.add("sin_requests")
        return None
    # Intento 1: autenticacion Windows SSPI
    sspi_error = None
    try:
        from requests_negotiate_sspi import HttpNegotiateAuth
        r = requests.get(url, auth=HttpNegotiateAuth(), timeout=20, allow_redirects=True)
        if r.status_code==200 and "image" in r.headers.get("Content-Type",""):
            _IMG_CACHE[url]=r.content; return r.content
        sspi_error = f"status={r.status_code} content-type={r.headers.get('Content-Type')}"
    except ImportError:
        sspi_error = "requests_negotiate_sspi no esta instalado (pip install requests_negotiate_sspi --break-system-packages)"
    except Exception as e:
        sspi_error = f"excepcion: {e}"
    # Intento 2: token Graph
    graph_error = None
    if _MS_TOKEN:
        try:
            hdrs={"Authorization":f"Bearer {_MS_TOKEN}"}
            r=requests.get(url,headers=hdrs,timeout=20,allow_redirects=True)
            if r.status_code==200 and "image" in r.headers.get("Content-Type",""):
                _IMG_CACHE[url]=r.content; return r.content
            graph_error = f"status={r.status_code} content-type={r.headers.get('Content-Type')}"
        except Exception as e:
            graph_error = f"excepcion: {e}"
    else:
        graph_error = "variable de entorno MS_GRAPH_TOKEN no configurada"
    clave = f"{sspi_error}|{graph_error}"
    if clave not in _FOTO_DEBUG_MOSTRADO:
        print(f"  [FOTOS] No se pudo descargar imagen. SSPI: {sspi_error} | Graph: {graph_error}")
        print(f"  [FOTOS] URL de ejemplo: {url}")
        _FOTO_DEBUG_MOSTRADO.add(clave)
    return None

def buscar_foto_local(orden, pid, carpeta_fotos):
    """
    Busca la foto de una pregunta en la carpeta local de fotos descargadas
    por Power Automate Cloud. Nombre esperado: foto_{orden}_P{pid}.jpg
    Prueba varias extensiones comunes.
    """
    orden_str = str(orden).strip().replace(".0", "")
    for ext in ["jpg", "jpeg", "png", "JPG", "JPEG", "PNG"]:
        nombre = f"foto_{orden_str}_P{pid}.{ext}"
        ruta = os.path.join(carpeta_fotos, nombre)
        if os.path.exists(ruta):
            with open(ruta, "rb") as f:
                return f.read()
    return None

def grilla_fotos(doc, row, preguntas_ids, carpeta_fotos=None):
    """Inserta grilla 2 columnas con foto de cada pregunta. Primero intenta
    la carpeta local de fotos (si existe una cache previa); si no la
    encuentra, descarga la foto directo desde la URL de SharePoint que
    trae la fila del Excel (columna mapeada en _FOTO_COL_MAP). Las
    preguntas sin foto disponible simplemente no aparecen en la grilla."""
    import io as _io
    orden = row.get("Orden de trabajo", "")

    # Primero se resuelve que preguntas SI tienen foto; las que no, se
    # descartan de la grilla en vez de mostrar un espacio vacio.
    con_foto = []
    for pid in preguntas_ids:
        img_bytes = None
        if carpeta_fotos:
            img_bytes = buscar_foto_local(orden, pid, carpeta_fotos)
        if not img_bytes:
            col_foto = _FOTO_COL_MAP.get(pid)
            if col_foto and col_foto in row.index and pd.notna(row[col_foto]):
                img_bytes = descargar_imagen(row[col_foto])
        if img_bytes:
            con_foto.append((pid, ETIQUETAS_FOTO.get(pid, f"P{pid}"), img_bytes))

    if not con_foto:
        return

    for i in range(0, len(con_foto), 2):
        par = con_foto[i:i+2]
        t = doc.add_table(rows=2, cols=2)
        t.style     = "Table Grid"
        t.alignment = WD_TABLE_ALIGNMENT.LEFT
        for col in t.columns:
            col.width = Cm(8.5)
        # Fila 0: etiquetas
        for j,(pid,etq,_) in enumerate(par):
            c = t.rows[0].cells[j]
            set_cell_bg(c,"E8EEF8")
            set_cell_borders(c, color="BBCCDD")
            p = c.paragraphs[0]
            critico = pid in CRITICAS
            run(p, f"P{pid} · ", bold=True, pt=8.5, color=C_DARK)
            run(p, etq, bold=critico, italic=critico, pt=8.5)
        if len(par)==1:
            c = t.rows[0].cells[1]
            set_cell_bg(c,"FFFFFF")
            set_cell_borders(c, color="FFFFFF")
        # Fila 1: imagen
        for j,(pid,etq,img_bytes) in enumerate(par):
            c = t.rows[1].cells[j]
            set_cell_bg(c,"FAFAFA")
            set_cell_borders(c, color="CCCCCC")
            c.height = Cm(6)
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            try:
                r2 = p.add_run()
                r2.add_picture(_io.BytesIO(img_bytes), width=Cm(7.8))
            except Exception:
                pass
        if len(par)==1:
            c = t.rows[1].cells[1]
            set_cell_bg(c,"FFFFFF")
            set_cell_borders(c, color="FFFFFF")
        doc.add_paragraph()

# =====================================================================
# LOGICA DE CALCULO
# =====================================================================
def get_numero(col):
    if RE_FOTO.search(col) or RE_INST.search(col): return None
    m = re.match(r"^(\d+)\.\s", col)
    return remap_pid(int(m.group(1))) if m else None

def build_column_map(df_columns):
    cm = defaultdict(list)
    for col in df_columns:
        n = get_numero(col)
        if n: cm[n].append(col)
    return cm

def score_pregunta(row, cols):
    vals = [str(row[c]).strip() for c in cols if pd.notna(row[c])]
    activos = [v for v in vals if v != NO_APLICA]
    if not activos: return 1.0
    return sum(1 for v in activos if v==CUMPLE)/len(activos)

def calcular_modulo(row, mod, col_map, es_frio=False):
    todas   = mod["preguntas"]
    frio_ok = mod.get("frio_aplica", todas)
    peso    = mod["peso"]
    activas = [p for p in todas if p in frio_ok] if es_frio else todas
    if not activas:
        return 0.0, peso, [], True
    ppeso = peso/len(activas)
    total = 0.0
    halls = []
    for pid in activas:
        cols = col_map.get(pid,[])
        if not cols:
            total += ppeso; continue
        sc = score_pregunta(row, cols)
        total += sc*ppeso
        if sc < 1.0:
            vals = {c:str(row[c]).strip() for c in cols if pd.notna(row[c])}
            nc   = [c for c,v in vals.items() if v==NO_CUMPLE]
            base = re.sub(r"^\d+\s+","",cols[0]).split("?")[0].strip()
            col_detalle = _DETALLE_COL_MAP.get(pid)
            detalle_txt = ""
            if col_detalle and col_detalle in row.index and pd.notna(row[col_detalle]):
                detalle_txt = str(row[col_detalle]).strip()
            if sc < 1.0:
                if detalle_txt:
                    print(f"  [DETALLE] P{pid}: encontrado -> \"{detalle_txt[:60]}\"")
                elif not col_detalle:
                    print(f"  [DETALLE] P{pid}: este Excel no tiene columna 'Detalle del incumplimiento' para esta pregunta todavia.")
                else:
                    print(f"  [DETALLE] P{pid}: la columna '{col_detalle}' existe pero esta vacia en esta fila.")
            if len(cols)==1:
                halls.append({"pregunta":f"P{pid}","descripcion":base+"?",
                              "resultado":NO_CUMPLE,"subpreguntas":[],"critico":pid in CRITICAS,
                              "detalle":detalle_txt})
            else:
                subs=[]
                for c in nc:
                    m2=re.search(r"\.\d+\.\d+\s+(.+)$",c) or re.search(r"\.\d+\s+(.+)$",c)
                    subs.append(m2.group(1) if m2 else c)
                denom=len([c for c in cols if str(row.get(c,"")).strip()!=NO_APLICA])
                halls.append({"pregunta":f"P{pid}","descripcion":base+"?",
                              "resultado":f"{len(nc)}/{denom} items no cumplen",
                              "subpreguntas":subs,"critico":pid in CRITICAS,
                              "detalle":detalle_txt})
    return round(total,2), round(peso,2), halls, False

def elaborar_hallazgo(hall):
    """Genera texto descriptivo elaborado del hallazgo para el informe."""
    pid_str = hall["pregunta"]
    pid = int(pid_str.replace("P",""))
    critico = hall["critico"]
    subs = hall["subpreguntas"]
    res  = hall["resultado"]
    if critico:
        prefijo = f"CRITICO {pid_str}"
    else:
        prefijo = pid_str

    # Texto base segun resultado
    if subs:
        n_nc = int(res.split("/")[0]) if "/" in res else len(subs)
        items = ", ".join(subs[:3])
        if len(subs)>3: items += f" y {len(subs)-3} mas"
        desc = f"{res}: {items}"
    else:
        desc = hall["descripcion"]

    detalle = hall.get("detalle","")
    return prefijo, desc, critico, detalle

def generar_accion(hall):
    pid = int(hall["pregunta"].replace("P",""))
    rec = RECOMENDACIONES.get(pid, "Revisar y corregir antes de proxima actividad.")
    plazo = "Inmediato" if hall["critico"] else ("7 dias" if pid<=21 else "15 dias")  # 20->21: se corrio +1 por la pregunta 18 nueva
    return rec, plazo

# =====================================================================
# GENERACION DEL DOCUMENTO
# =====================================================================
def generar_informe(row, col_map, carpeta_salida, carpeta_fotos=None):
    # Metadatos
    auditor   = str(row.get("Nombre","")).strip()
    tipo_aud  = str(row.get("Tipo de Auditoria","")).strip()
    fecha_raw = row.get("Fecha de Auditoria","")
    try:    fecha = pd.to_datetime(fecha_raw).strftime("%d/%m/%Y")
    except: fecha = str(fecha_raw)
    orden     = str(row.get("Orden de trabajo","")).strip().replace(".0","")
    dni       = str(row.get("Numero de Identidad del especialista","")).strip().replace(".0","")
    partner   = str(row.get("Partner Auditado","SinPartner")).strip()
    distrito  = str(row.get("Distrito de Auditoria","")).strip()
    tipo_act  = str(row.get("Tipo de Actividad","")).strip()

    tipo_aud_norm = (tipo_aud.lower()
                     .replace('í','i').replace('ó','o').replace('á','a')
                     .replace('é','e').replace('ú','u'))
    es_frio = "frio" in tipo_aud_norm

    # Calcular modulos
    resumen = []
    todos_halls = []
    puntaje_total = 0.0
    peso_activo   = 0.0
    criticos_nc   = []

    for mod in MODULOS:
        ob, mx, halls, na = calcular_modulo(row, mod, col_map, es_frio)
        pct = round(ob/mx*100,1) if mx>0 and not na else None
        resumen.append({"mod":mod,"obtenido":ob,"maximo":mx,"pct":pct,"hallazgos":halls,"no_aplica":na})
        if not na:
            puntaje_total += ob
            peso_activo   += mx
            todos_halls.extend(halls)
            for h in halls:
                if h["critico"]: criticos_nc.append(h)

    # Reescalar
    if peso_activo>0 and peso_activo<100:
        puntaje_final = round(puntaje_total*100/peso_activo,2)
    else:
        puntaje_final = round(puntaje_total,2)

    aprobado       = puntaje_final >= 80.0 and not criticos_nc
    resultado_txt  = "APROBADO" if aprobado else "DESAPROBADO"
    color_resultado= "2E7D10"   if aprobado else "C00000"
    pts_sobre      = int(peso_activo)

    # ---- DOCUMENTO ----
    doc = Document()
    for sec in doc.sections:
        sec.top_margin    = Cm(1.8)
        sec.bottom_margin = Cm(1.8)
        sec.left_margin   = Cm(2.2)
        sec.right_margin  = Cm(1.8)
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(10)

    # -- CABECERA --
    th = doc.add_table(rows=1, cols=2)
    th.style = "Table Grid"
    th.columns[0].width = Cm(10)
    th.columns[1].width = Cm(7)
    cl = th.cell(0,0); cr = th.cell(0,1)
    set_cell_borders(cl, color="FFFFFF", sides="none")
    set_cell_borders(cr, color="FFFFFF", sides="none")
    set_cell_margins(cl, top=180, bottom=180, left=160, right=120)
    set_cell_margins(cr, top=180, bottom=180, left=120, right=160)
    pl = cl.paragraphs[0]
    if os.path.isfile(LOGO_PATH):
        try:
            rlogo = pl.add_run()
            rlogo.add_picture(LOGO_PATH, height=Cm(0.9))
        except Exception:
            run(pl,"DASHBOARD DE AUDITORÍA",bold=True,color=C_BLUE,pt=13)
    else:
        run(pl,"DASHBOARD DE AUDITORÍA",bold=True,color=C_BLUE,pt=13)
    run(pl,"",color=C_DARK,pt=10)
    pr = cr.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run(pr,f"Informe #{orden}  |  {fecha}",color=C_DARK,pt=10)
    doc.add_paragraph()

    # -- TITULO --
    tp = doc.add_paragraph()
    tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run(tp,f"INFORME DE AUDITORIA DE {tipo_act.upper()}",bold=True,color=C_BLUE,pt=15)
    sp = doc.add_paragraph()
    sp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run(sp,"Dashboard de Auditoría  —  Calidad y Auditoría de Campo",italic=True,color=C_GRAY,pt=10)
    doc.add_paragraph()

    # -- DATOS GENERALES --
    datos=[("Tipo de Auditoria",tipo_aud),("Fecha",fecha),("Auditor",auditor),
           ("Orden OFSC",orden),("Partner auditado",partner),
           ("Distrito",distrito),("Tipo de actividad",tipo_act)]
    td = doc.add_table(rows=len(datos),cols=2)
    td.style="Table Grid"
    td.columns[0].width=Cm(5); td.columns[1].width=Cm(12)
    for i,(k,v) in enumerate(datos):
        bg="EEF2FA" if i%2==0 else "FFFFFF"
        ck=td.cell(i,0); cv=td.cell(i,1)
        set_cell_bg(ck,"E0E8F5"); set_cell_bg(cv,bg)
        run(ck.paragraphs[0],k,bold=True,pt=9,color=C_DARK)
        run(cv.paragraphs[0],v,pt=9)
    doc.add_paragraph()

    # -- BANNER RESULTADO --
    tb=doc.add_table(rows=1,cols=1)
    tb.style="Table Grid"
    cb=tb.cell(0,0)
    set_cell_bg(cb,color_resultado)
    pb=cb.paragraphs[0]
    pb.alignment=WD_ALIGN_PARAGRAPH.CENTER
    puntaje_raw = round(sum(rm["obtenido"] for rm in resumen if not rm["no_aplica"]),2)
    nota_escala = f"  ({pts_sobre} pts = 100%)" if es_frio else ""
    run(pb,f"RESULTADO: {resultado_txt}  |  {puntaje_final:.1f}%{nota_escala}",
        bold=True,color=C_WHITE,pt=12)
    doc.add_paragraph()

    # -- ALERTA CRITICO (si aplica) --
    if criticos_nc:
        ta=doc.add_table(rows=1,cols=1)
        ta.style="Table Grid"
        ca=ta.cell(0,0)
        set_cell_bg(ca,"7B0000")
        pa=ca.paragraphs[0]
        pa.alignment=WD_ALIGN_PARAGRAPH.LEFT
        crit_txt = "  |  ".join([f"{h['pregunta']} — {h['descripcion']}" for h in criticos_nc])
        run(pa,f"DESCALIFICACION AUTOMATICA POR INCUMPLIMIENTO CRITICO: {crit_txt}",
            bold=True,color=C_WHITE,pt=9)
        doc.add_paragraph()

    # ---- 1. RESUMEN EJECUTIVO ----
    heading(doc,"1. Resumen Ejecutivo")

    # Tabla resumen modulos
    total_pregs = sum(
        len(rm["mod"].get("frio_aplica",rm["mod"]["preguntas"])) if es_frio else len(rm["mod"]["preguntas"])
        for rm in resumen if not rm["no_aplica"]
    )
    hdrs=["Modulo","Pregs.","Peso (pts)","Cumplim.","Fotos"]
    rows_res=[]
    for rm in resumen:
        m=rm["mod"]
        if rm["no_aplica"]:
            rows_res.append([f"{m['emoji']} {m['id']}. {m['nombre']}","—","No Aplica","No Aplica","—"])
        else:
            npa = len(m.get("frio_aplica",m["preguntas"])) if es_frio else len(m["preguntas"])
            # contar fotos disponibles
            n_fotos = sum(1 for pid in m["preguntas"] if _FOTO_COL_MAP.get(pid))
            pct_s = f"{rm['pct']:.0f}%" if rm["pct"] is not None else "—"
            peso_pct = f"{rm['maximo']:.0f} pts"
            rows_res.append([
                f"{m['emoji']} {m['id']}. {m['nombre']}",
                str(npa),
                peso_pct,
                pct_s,
                str(n_fotos) if n_fotos else "—",
            ])
    rows_res.append([
        "PUNTAJE TOTAL",
        str(total_pregs),
        f"{pts_sobre} pts = 100%",
        f"{puntaje_final:.1f}%  →  {resultado_txt}",
        "—",
    ])
    simple_table(doc,hdrs,rows_res,widths_cm=[6.0,1.8,2.6,3.2,1.8])
    doc.add_paragraph()

    # Observacion general
    op=doc.add_paragraph()
    run(op,"Observacion general:  ",bold=True,pt=10)
    tipo_txt = "auditoria en frio" if es_frio else "auditoria en caliente"
    obs=(f"La {tipo_txt} al especialista DNI {dni} del partner {partner} en {distrito} "
         f"obtuvo {puntaje_final:.1f}% ({resultado_txt}). ")
    if criticos_nc:
        nc_desc=" | ".join([f"{h['pregunta']} ({h['descripcion'][:40]})" for h in criticos_nc])
        obs+=f"Incumplimiento critico detectado en: {nc_desc}. Se requiere accion inmediata."
    elif todos_halls:
        obs+=f"Se identificaron {len(todos_halls)} hallazgo(s) que requieren accion correctiva."
    else:
        obs+="No se identificaron hallazgos. Actividad cumple con todos los criterios."
    run(op,obs,pt=10)

    # ---- DETALLE POR MODULO ----
    for rm in resumen:
        m=rm["mod"]
        doc.add_paragraph()
        heading(doc,f"{m['emoji']}  {m['id']}. {m['nombre']}",lvl=2)

        if rm["no_aplica"]:
            p=doc.add_paragraph()
            p.paragraph_format.left_indent=Cm(0.5)
            run(p,"No aplica para Auditoria en Frio.",italic=True,color=C_GRAY,pt=9)
            continue

        # Puntaje modulo
        pct_c = C_GREEN if rm["pct"]>=80 else (C_AMBER if rm["pct"]>=50 else C_RED)
        pm=doc.add_paragraph()
        # mini tabla puntaje modulo
        tmini=doc.add_table(rows=1,cols=2)
        tmini.style="Table Grid"
        tmini.columns[0].width=Cm(9); tmini.columns[1].width=Cm(8)
        set_cell_bg(tmini.cell(0,0),"EEF2FA")
        set_cell_bg(tmini.cell(0,1),"EEF2FA")
        run(tmini.cell(0,0).paragraphs[0],f"Cumplimiento del modulo: ",pt=9)
        run(tmini.cell(0,0).paragraphs[0],f"{rm['pct']:.0f}%",bold=True,color=pct_c,pt=9)
        run(tmini.cell(0,1).paragraphs[0],f"Peso del modulo: {rm['maximo']:.0f} pts",pt=9)

        if not rm["hallazgos"]:
            p=doc.add_paragraph()
            p.paragraph_format.left_indent=Cm(0.5)
            run(p,"Sin hallazgos — modulo cumple al 100%",italic=True,color=C_GREEN,pt=9)
        else:
            ph=doc.add_paragraph()
            run(ph,"Hallazgos identificados:",bold=True,pt=9)
            # Tabla de hallazgos (estilo del template)
            th2=doc.add_table(rows=len(rm["hallazgos"])+1,cols=3)
            th2.style="Table Grid"
            th2.columns[0].width=Cm(0.8); th2.columns[1].width=Cm(11.2); th2.columns[2].width=Cm(5.0)
            hi0,hi1,hi2 = th2.rows[0].cells
            set_cell_bg(hi0,"1F3864"); set_cell_bg(hi1,"1F3864"); set_cell_bg(hi2,"1F3864")
            run(hi0.paragraphs[0],"",bold=True,color=C_WHITE,pt=8)
            run(hi1.paragraphs[0],"Hallazgo",bold=True,color=C_WHITE,pt=8)
            run(hi2.paragraphs[0],"Observaciones",bold=True,color=C_WHITE,pt=8)
            for ri,hall in enumerate(rm["hallazgos"], start=1):
                bg="FFF0F0" if hall["critico"] else ("F8F8F8" if ri%2==0 else "FFFFFF")
                ci=th2.cell(ri,0); cd=th2.cell(ri,1); co=th2.cell(ri,2)
                set_cell_bg(ci,bg); set_cell_bg(cd,bg); set_cell_bg(co,bg)
                # Icono critico
                run(ci.paragraphs[0],"CRIT" if hall["critico"] else "",
                    bold=True,color=C_RED,pt=8)
                # Descripcion elaborada
                prefijo,desc,crit,detalle=elaborar_hallazgo(hall)
                pd2=cd.paragraphs[0]
                run(pd2,f"{prefijo}: " if crit else "",bold=True,color=C_RED,pt=9)
                run(pd2,desc,pt=9)
                po=co.paragraphs[0]
                if detalle:
                    run(po,"Observaciones: ",bold=True,pt=8.5,color=C_DARK)
                    run(po,detalle,pt=8.5,italic=True)
                else:
                    run(po,"—",pt=8.5,color=C_GRAY)

        # Fotos del modulo
        doc.add_paragraph()
        pf=doc.add_paragraph()
        run(pf,"Evidencia fotografica",bold=True,pt=9,color=C_DARK)
        if m["id"]==6:
            pe=doc.add_paragraph()
            pe.paragraph_format.left_indent=Cm(0.5)
            run(pe,"Este modulo no requiere evidencia fotografica.",italic=True,color=C_GRAY,pt=9)
        else:
            grilla_fotos(doc, row, m["preguntas"], carpeta_fotos)

    # ---- CONCLUSIONES ----
    doc.add_paragraph()
    heading(doc,"2. Conclusiones y Acciones Requeridas")

    if not todos_halls:
        pc=doc.add_paragraph()
        run(pc,"No se registraron hallazgos. La actividad cumple con todos los criterios auditados.",
            italic=True,pt=10)
    else:
        hdrs_acc=["Hallazgo","Observaciones","Accion correctiva","Responsable","Plazo"]
        rows_acc=[]
        for hall in todos_halls:
            rec,plazo=generar_accion(hall)
            prefijo,desc,crit,detalle=elaborar_hallazgo(hall)
            rows_acc.append([
                f"{prefijo}: {desc}",
                detalle if detalle else "—",
                rec,
                "ET / Partner",
                plazo,
            ])
        simple_table(doc,hdrs_acc,rows_acc,widths_cm=[4.5,4.0,5.0,2.0,2.0])

    doc.add_paragraph()

    # ---- FIRMAS ----
    tf=doc.add_table(rows=1,cols=1)
    tf.style="Table Grid"
    tf.columns[0].width=Cm(17.0)
    set_cell_bg(tf.cell(0,0),"F2F2F2")
    run(tf.cell(0,0).paragraphs[0],
        f"Firma del Auditor\n\n_________________________\n{auditor}\n{fecha}",pt=9)

    # ---- PIE DE PAGINA ----
    for sec in doc.sections:
        fp=sec.footer.paragraphs[0]
        fp.alignment=WD_ALIGN_PARAGRAPH.CENTER
        run(fp,f"Confidencial  —  Uso interno  |  Generado: {datetime.now().strftime('%d/%m/%Y %H:%M')}",
            pt=8,color=C_GRAY)

    # ---- GUARDAR ----
    partner_clean = re.sub(r'[\\/:*?"<>|]','_',partner)
    carpeta_p = os.path.join(carpeta_salida, partner_clean)
    os.makedirs(carpeta_p, exist_ok=True)
    try: fecha_fn=pd.to_datetime(fecha_raw).strftime("%Y%m%d")
    except: fecha_fn="sin_fecha"
    nombre=f"Auditoria_{fecha_fn}_Orden{orden}_DNI{dni}.docx"
    ruta=os.path.join(carpeta_p,nombre)
    doc.save(ruta)
    return ruta

# =====================================================================
# MAIN
# =====================================================================
def main(archivo_entrada, carpeta_salida, carpeta_fotos=None):
    print(f"Leyendo: {archivo_entrada}")
    if carpeta_fotos:
        print(f"Carpeta de fotos: {carpeta_fotos}")
        if os.path.isdir(carpeta_fotos):
            n_fotos = len([f for f in os.listdir(carpeta_fotos) if f.lower().endswith(('.jpg','.jpeg','.png'))])
            print(f"  {n_fotos} foto(s) encontradas en la carpeta.")
        else:
            print(f"  AVISO: la carpeta de fotos no existe todavia.")
    # CORRECCION (Valeria, 28/09/2026): antes decia "pd.read_excel(archivo_entrada)"
    # a secas, sin indicar hoja -- eso lee SOLO la primera hoja del Excel
    # ("Data", la vieja de 38 preguntas). Desde que Forms creo la hoja
    # "Data1" el 01/09/2026, TODAS las respuestas nuevas quedan ahi, no en
    # "Data" -- este script llevaba desde esa fecha sin ver, y por lo tanto
    # sin generar informe de, ninguna auditoria nueva (confirmado con
    # Valeria: el ultimo informe generado fue el 01/09/2026). Se usa
    # leer_formulario_completo(), la misma funcion que ya usa
    # build_dashboard_data.py para el dashboard, que junta "Data" + "Data1"
    # con la numeracion ya unificada (ver esa funcion mas arriba).
    df = leer_formulario_completo(archivo_entrada)
    print(f"  {len(df)} filas encontradas.")

    col_map = build_column_map(df.columns)
    build_foto_col_map(df.columns)

    # Columnas de preguntas para detectar No Cumple
    preg_cols=[c for c in df.columns
               if not RE_FOTO.search(c) and not RE_INST.search(c) and get_numero(c)]

    generados=0; omitidos=0; existentes=0

    for idx,row in df.iterrows():
        # Saltar filas sin datos basicos
        orden_val  = str(row.get("Orden de trabajo","")).strip()
        partner_v  = str(row.get("Partner Auditado","")).strip()
        if not orden_val or orden_val in ["nan",""] or not partner_v or partner_v=="nan":
            omitidos+=1; continue

        # Tiene No Cumple?
        if not any(str(row[c]).strip()==NO_CUMPLE for c in preg_cols if pd.notna(row[c])):
            omitidos+=1; continue

        # Ya existe?
        fecha_raw=row.get("Fecha de Auditoria","")
        try:    fecha_fn=pd.to_datetime(fecha_raw).strftime("%Y%m%d")
        except: fecha_fn="sin_fecha"
        dni_v  = str(row.get("Numero de Identidad del especialista","")).strip().replace(".0","")
        orden_clean=orden_val.replace(".0","")
        partner_clean=re.sub(r'[\\/:*?"<>|]','_',partner_v)
        nombre=f"Auditoria_{fecha_fn}_Orden{orden_clean}_DNI{dni_v}.docx"
        ruta_esp=os.path.join(carpeta_salida,partner_clean,nombre)
        if os.path.exists(ruta_esp):
            existentes+=1
            print(f"  OMITIDO (ya existe): {nombre}")
            continue

        try:
            ruta=generar_informe(row,col_map,carpeta_salida,carpeta_fotos)
            generados+=1
            print(f"  OK: {ruta}")
        except Exception as e:
            import traceback
            print(f"  ERROR fila {idx}: {e}")
            traceback.print_exc()

    print(f"\n{'='*60}")
    print(f"  Generados   : {generados}")
    print(f"  Ya existian : {existentes}")
    print(f"  Sin hallazgos/vacias: {omitidos}")
    print(f"  Carpeta     : {carpeta_salida}")
    print(f"{'='*60}\n")

if __name__=="__main__":
    parser=argparse.ArgumentParser()
    parser.add_argument("--entrada",default=ARCHIVO_ENTRADA_DEFAULT)
    parser.add_argument("--salida", default=CARPETA_SALIDA_DEFAULT)
    parser.add_argument("--fotos",  default=CARPETA_FOTOS_DEFAULT)
    parser.add_argument("--evidencias", default=CARPETA_EVIDENCIAS_LOCAL,
                         help="Carpeta local sincronizada con la biblioteca de evidencias de SharePoint")
    args=parser.parse_args()
    CARPETA_EVIDENCIAS_LOCAL = args.evidencias
    main(args.entrada,args.salida,args.fotos)
