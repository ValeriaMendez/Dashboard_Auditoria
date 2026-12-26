"""Normalizacion de nombres (Valeria, 03/11/2026): distritos y nombres de ET.

- canon_distrito("Jesus Maria") -> "Jesús María"; "Callao - La Perla" -> "La Perla";
  "Surco" -> "Santiago de Surco"; "Magdalena" -> "Magdalena del Mar"; "nan" -> "".
- canon_nombre_et("ALFA_MUÑOZ RIOS PEDRO") -> "Muñoz Rios Pedro" (sin prefijo de socio,
  formato Titulo). "CALIDAD_CAMPO" (marcador de OFSC) se deja igual.
El dashboard (index.html) tiene la misma lista en JS (DIST_LISTA) -- si se cambia una, cambiar la otra.
"""
from __future__ import annotations

import re
import unicodedata

DISTRITOS = [
    "Ancón", "Ate", "Barranco", "Bellavista", "Breña", "Callao", "Carabayllo", "Carmen de la Legua Reynoso",
    "Cercado de Lima", "Chaclacayo", "Chorrillos", "Cieneguilla", "Comas", "El Agustino", "Independencia",
    "Jesús María", "La Molina", "La Perla", "La Punta", "La Victoria", "Lince", "Los Olivos", "Lurigancho",
    "Lurín", "Magdalena del Mar", "Mi Perú", "Miraflores", "Pachacámac", "Pucusana", "Pueblo Libre",
    "Puente Piedra", "Punta Hermosa", "Punta Negra", "Rímac", "San Bartolo", "San Borja", "San Isidro",
    "San Juan de Lurigancho", "San Juan de Miraflores", "San Luis", "San Martín de Porres", "San Miguel",
    "Santa Anita", "Santa María del Mar", "Santa Rosa", "Santiago de Surco", "Surquillo", "Ventanilla",
    "Villa El Salvador", "Villa María del Triunfo",
]
_ALIAS = {
    "SURCO": "Santiago de Surco", "MAGDALENA": "Magdalena del Mar", "LIMA": "Cercado de Lima",
    "CERCADO": "Cercado de Lima", "CALLAO LA PERLA": "La Perla", "LA PERLA CALLAO": "La Perla",
    "CALLAO BELLAVISTA": "Bellavista", "BELLAVISTA CALLAO": "Bellavista", "NAN": "", "NONE": "",
    "SJL": "San Juan de Lurigancho", "SMP": "San Martín de Porres", "VES": "Villa El Salvador",
    "VMT": "Villa María del Triunfo", "SJM": "San Juan de Miraflores",
}


def _clave(s: str) -> str:
    x = unicodedata.normalize("NFD", str(s or ""))
    x = "".join(c for c in x if unicodedata.category(c) != "Mn").upper()
    x = re.sub(r"[^A-Z0-9 ]+", " ", x)
    return " ".join(x.split())


_CANON = {_clave(d): d for d in DISTRITOS}
_CANON.update({k: v for k, v in _ALIAS.items()})


def canon_distrito(s) -> str:
    if s is None:
        return ""
    k = _clave(s)
    if not k:
        return ""
    if k in _CANON:
        return _CANON[k]
    t = " ".join(str(s).split()).title()
    for w in (" De ", " Del ", " La ", " Los ", " Las ", " El "):
        t = t.replace(w, w.lower())
    return t


_PARTICULAS = {"de", "del", "la", "las", "los", "san", "santa", "da", "di", "van", "von"}


def canon_nombre_et(s) -> str:
    """Nombre CORTO "Apellido Nombre" (Valeria, 03/11/2026: todo se ve en nombre corto), sin prefijo de
    socio y en formato Titulo. Los nombres de OFSC vienen "APELLIDO1 APELLIDO2 NOMBRE1 NOMBRE2": se
    queda el 1.er apellido + el 1.er nombre. Si ya viene corto (2 palabras) no se toca."""
    n = " ".join(str(s or "").split())
    if not n or re.fullmatch(r"CALIDAD_?CAMPO", n, re.I):
        return n
    n = re.sub(r"^(ALFAC|ALFA|BETA)[_ ]+", "", n, flags=re.I)
    n = re.sub(r"(^|[\s'-])(\S)", lambda m: m.group(1) + m.group(2).upper(), n.lower())
    # agrupa particulas con la palabra que sigue ("Del Castillo" = 1 palabra)
    grupos, i, toks = [], 0, n.split()
    while i < len(toks):
        g = toks[i]
        while g.split()[-1].lower() in _PARTICULAS and i + 1 < len(toks):
            i += 1
            g += " " + toks[i]
        grupos.append(g)
        i += 1
    return n if len(grupos) <= 2 else f"{grupos[0]} {grupos[2]}"
