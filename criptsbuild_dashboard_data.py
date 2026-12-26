[1mdiff --git a/scripts/build_dashboard_data.py b/scripts/build_dashboard_data.py[m
[1mindex f1ddd97..eb022be 100644[m
[1m--- a/scripts/build_dashboard_data.py[m
[1m+++ b/scripts/build_dashboard_data.py[m
[36m@@ -26,7 +26,9 @@[m [mfrom __future__ import annotations[m
 import argparse[m
 import json[m
 import os[m
[32m+[m[32mimport re[m
 import sys[m
[32m+[m[32mimport unicodedata[m
 [m
 import pandas as pd[m
 [m
[36m@@ -47,6 +49,84 @@[m [mALIAS_AUDITOR = {[m
 }[m
 [m
 [m
[32m+[m[32mdef _sin_tildes(s: str) -> str:[m
[32m+[m[32m    return unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode("ascii")[m
[32m+[m
[32m+[m
[32m+[m[32mdef _en_formato_titulo(s: str) -> str:[m
[32m+[m[32m    """'PEREZ LOPEZ JUAN CARLOS' / 'muñoz pedro' -> 'Perez Lopez Juan Carlos'."""[m
[32m+[m[32m    return " ".join(w.capitalize() for w in s.split() if w)[m
[32m+[m
[32m+[m
[32m+[m[32mdef unificar_nombres_tecnicos(auditorias: list[dict]) -> None:[m
[32m+[m[32m    """Unifica el nombre del tecnico (campo 'recurso'), en el lugar, sobre la[m
[32m+[m[32m    lista completa de auditorias ya armada.[m
[32m+[m
[32m+[m[32m    Hallazgo de Valeria el 14/09/2026 (capturas de pantalla del grafico[m
[32m+[m[32m    "Auditorias por especialista" filtrado por socio): el mismo tecnico[m
[32m+[m[32m    aparecia repetido con formatos distintos segun de donde salio el cruce[m
[32m+[m[32m    de OT -> tecnico, partiendo sus auditorias en 2 o hasta 3 barras[m
[32m+[m[32m    distintas del grafico y contandolo varias veces en "Tecnicos[m
[32m+[m[32m    evaluados":[m
[32m+[m[32m      - Base_OFSC.xlsx a veces solo trae "Apellido Nombre" (2 palabras),[m
[32m+[m[32m        ej. "Perez Juan".[m
[32m+[m[32m      - mapa_tecnicos_ofsc.json (scraper de OFSC, ver[m
[32m+[m[32m        scripts/actualizar_mapa_tecnicos.py) trae el nombre completo, a[m
[32m+[m[32m        veces con un prefijo de socio pegado adelante, ej. "ALFA_PEREZ[m
[32m+[m[32m        LOPEZ JUAN CARLOS" o sin prefijo "PEREZ LOPEZ JUAN CARLOS".[m
[32m+[m[32m    Importante: ese prefijo BETA_/ALFA_ es el socio con el que OFSC tiene[m
[32m+[m[32m    catalogado al tecnico, y NO tiene por que coincidir con el campo[m
[32m+[m[32m    'partner' (Partner Auditado) de una auditoria puntual -- son 2 cosas[m
[32m+[m[32m    distintas (un tecnico de un socio puede quedar registrado auditando[m
[32m+[m[32m    una instalacion del otro socio). Por eso el prefijo se descarta SOLO[m
[32m+[m[32m    para el nombre que se muestra; el filtro por socio del dashboard sigue[m
[32m+[m[32m    usando 'partner', nunca el nombre del tecnico.[m
[32m+[m
[32m+[m[32m    Estrategia: si un nombre "corto" (2 palabras, "Apellido Nombre") y un[m
[32m+[m[32m    nombre "largo" (nombre completo, con o sin prefijo de socio) comparten[m
[32m+[m[32m    el primer apellido y el primer o segundo nombre, se asume que son la[m
[32m+[m[32m    misma persona y se deja el nombre largo (mas completo) como canonico.[m
[32m+[m[32m    Todo se devuelve en formato "Titulo" (una sola mayuscula inicial por[m
[32m+[m[32m    palabra) para que se vea igual sin importar como vino de origen.[m
[32m+[m[32m    """[m
[32m+[m[32m    PREFIJOS_SOCIO = ("BETA_", "ALFA_")[m
[32m+[m
[32m+[m[32m    def _sin_prefijo(n: str) -> str:[m
[32m+[m[32m        for p in PREFIJOS_SOCIO:[m
[32m+[m[32m            if n.upper().startswith(p):[m
[32m+[m[32m                return n[len(p):].strip()[m
[32m+[m[32m        return n[m
[32m+[m
[32m+[m[32m    nombres_crudos = sorted({a["recurso"] for a in auditorias if a.get("recurso")})[m
[32m+[m[32m    largos = [n for n in nombres_crudos if len(_sin_prefijo(n).split()) != 2][m
[32m+[m
[32m+[m[32m    # candidatos "largos" indexados por (primer apellido, un nombre de pila)[m
[32m+[m[32m    largo_index: dict[tuple[str, str], str] = {}[m
[32m+[m[32m    for n in largos:[m
[32m+[m[32m        limpio = _sin_tildes(_sin_prefijo(n)).upper()[m
[32m+[m[32m        palabras = limpio.split()[m
[32m+[m[32m        claves = [][m
[32m+[m[32m        if len(palabras) == 4:[m
[32m+[m[32m            claves.append((palabras[0], palabras[2]))[m
[32m+[m[32m        elif len(palabras) == 3:[m
[32m+[m[32m            claves.append((palabras[0], palabras[1]))[m
[32m+[m[32m            claves.append((palabras[0], palabras[2]))[m
[32m+[m[32m        for clave in claves:[m
[32m+[m[32m            largo_index.setdefault(clave, _sin_prefijo(n))[m
[32m+[m
[32m+[m[32m    canon: dict[str, str] = {}[m
[32m+[m[32m    for n in nombres_crudos:[m
[32m+[m[32m        base = _sin_prefijo(n)[m
[32m+[m[32m        if len(base.split()) == 2:[m
[32m+[m[32m            clave = tuple(_sin_tildes(base).upper().split())[m
[32m+[m[32m            base = largo_index.get(clave, base)[m
[32m+[m[32m        canon[n] = _en_formato_titulo(base)[m
[32m+[m
[32m+[m[32m    for a in auditorias:[m
[32m+[m[32m        if a.get("recurso"):[m
[32m+[m[32m            a["recurso"] = canon[a["recurso"]][m
[32m+[m
[32m+[m
 def normalizar_auditor(nombre: str) -> str:[m
     return ALIAS_AUDITOR.get(nombre, nombre)[m
 [m
[36m@@ -192,6 +272,12 @@[m [mdef procesar(ruta_formulario: str, ruta_ofsc: str | None, ruta_salida: str,[m
 [m
     _builtins.print = _print_original[m
 [m
[32m+[m[32m    # 14/09/2026: unifica el nombre del tecnico ANTES de calcular nada mas[m
[32m+[m[32m    # (asi "Tecnicos evaluados", el grafico por especialista, etc. ya[m
[32m+[m[32m    # cuentan una sola vez a cada persona, sin importar con que formato[m
[32m+[m[32m    # vino su nombre desde Base_OFSC o el mapa acumulado del scraper).[m
[32m+[m[32m    unificar_nombres_tecnicos(auditorias)[m
[32m+[m
     incumplimientos_frecuentes = sorted(frecuencia.items(), key=lambda x: -x[1])[m
 [m
     salida = {"auditorias": auditorias, "incumplimientos_frecuentes": incumplimientos_frecuentes}[m
