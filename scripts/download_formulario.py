#!/usr/bin/env python3
"""
download_formulario.py
------------------------
Descarga "Formulario Auditoria.xlsx" directo desde el link de SharePoint
compartido con el equipo, usando Microsoft Graph (autenticado con
graph_auth.py -- login real contra Microsoft, sin contraseñas de por medio).

Uso:
    python scripts/graph_auth.py                 # (una vez) inicia sesión
    python scripts/download_formulario.py --salida data/output/formulario_auditoria.xlsx
"""
from __future__ import annotations

import argparse
import base64
import os
from pathlib import Path

import requests
from dotenv import load_dotenv

from graph_auth import get_token

load_dotenv()

GRAPH_BASE = "https://graph.microsoft.com/v1.0"


def encode_sharing_url(url: str) -> str:
    """Convierte un link normal de SharePoint/OneDrive al formato que pide
    el endpoint /shares/ de Microsoft Graph."""
    b64 = base64.urlsafe_b64encode(url.encode("utf-8")).decode("utf-8")
    b64 = b64.rstrip("=")
    return "u!" + b64


def descargar(url_compartido: str, salida: Path, token: str) -> None:
    share_id = encode_sharing_url(url_compartido)
    headers = {"Authorization": f"Bearer {token}"}

    # Metadata primero (útil para confirmar que apunta al archivo correcto)
    meta = requests.get(f"{GRAPH_BASE}/shares/{share_id}/driveItem", headers=headers, timeout=30)
    meta.raise_for_status()
    info = meta.json()
    print(f"Archivo encontrado: {info.get('name')} ({info.get('size')} bytes, "
          f"modificado {info.get('lastModifiedDateTime')})")

    content = requests.get(f"{GRAPH_BASE}/shares/{share_id}/driveItem/content", headers=headers, timeout=60)
    content.raise_for_status()

    salida.parent.mkdir(parents=True, exist_ok=True)
    salida.write_bytes(content.content)
    print(f"OK -> {salida}")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--url", default=os.environ.get(
        "FORMULARIO_AUDITORIA_URL",
        "https://ejemplo.sharepoint.com/Formulario%20Auditoria.xlsx",
    ))
    ap.add_argument("--salida", required=True)
    args = ap.parse_args()

    token = get_token()
    descargar(args.url, Path(args.salida), token)


if __name__ == "__main__":
    main()
