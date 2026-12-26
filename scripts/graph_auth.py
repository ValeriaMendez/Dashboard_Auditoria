#!/usr/bin/env python3
"""
graph_auth.py
--------------
Login seguro contra Microsoft (OAuth "device code flow") para poder leer
archivos de OneDrive/SharePoint vía Microsoft Graph -- SIN que tu
contraseña pase nunca por mí ni por ningún script.

Cómo funciona (importante entender esto):
  1. Este script le pide a Microsoft un código de 9 dígitos.
  2. TÚ abres https://microsoft.com/devicelogin en TU navegador (donde ya
     tienes tu sesión, o te loguea a Microsoft directamente -- nunca a mí),
     escribes el código, y te logueas con tu usuario/clave de la empresa ahí,
     en la página oficial de Microsoft.
  3. Microsoft le entrega a este script un "token" de acceso (no tu
     contraseña) con permiso para leer archivos, válido por un tiempo y
     renovable.
  4. Ese token se guarda cifrado-ish en un archivo local
     (.token_cache.json, en .gitignore, nunca se sube a GitHub) para no
     tener que loguearte cada vez.

Requisito previo (una sola vez): registrar una App en Azure AD /
Microsoft Entra de la empresa. Ver docs/guia_microsoft_graph.md para el
paso a paso. Necesitas de ahí:
  - GRAPH_CLIENT_ID  (Id. de aplicación)
  - GRAPH_TENANT_ID  (Id. de directorio / tenant)

Uso:
    python scripts/graph_auth.py          # hace login si hace falta y prueba el token
"""
from __future__ import annotations

import json
import os
from pathlib import Path

import msal
from dotenv import load_dotenv

load_dotenv()

ROOT = Path(__file__).resolve().parent.parent
CACHE_PATH = ROOT / ".token_cache.json"
SCOPES = ["Files.Read", "Sites.Read.All"]
# Nota: no se incluye "offline_access" en la lista -- MSAL lo agrega solo
# (es un scope "reservado"; pasarlo a mano tira ValueError).


def _build_app() -> msal.PublicClientApplication:
    client_id = os.environ["GRAPH_CLIENT_ID"]
    tenant_id = os.environ["GRAPH_TENANT_ID"]
    authority = f"https://login.microsoftonline.com/{tenant_id}"

    cache = msal.SerializableTokenCache()
    if CACHE_PATH.exists():
        cache.deserialize(CACHE_PATH.read_text(encoding="utf-8"))

    app = msal.PublicClientApplication(client_id, authority=authority, token_cache=cache)
    app._cache_ref = cache  # guardado para poder persistir después (ver save_cache)
    return app


def _save_cache(app: msal.PublicClientApplication) -> None:
    cache = app._cache_ref
    if cache.has_state_changed:
        CACHE_PATH.write_text(cache.serialize(), encoding="utf-8")


def get_token() -> str:
    """Devuelve un access token válido, logueándose por device code si hace falta."""
    app = _build_app()

    accounts = app.get_accounts()
    result = None
    if accounts:
        # Ya hay una sesión guardada -> intenta renovar el token en silencio,
        # sin pedirte loguearte de nuevo.
        result = app.acquire_token_silent(SCOPES, account=accounts[0])

    if not result:
        flow = app.initiate_device_flow(scopes=SCOPES)
        if "user_code" not in flow:
            raise RuntimeError(f"No se pudo iniciar el login: {flow}")
        print("\n" + "=" * 60)
        print(flow["message"])  # instrucciones oficiales de Microsoft
        print("=" * 60 + "\n")
        result = app.acquire_token_by_device_flow(flow)  # bloquea hasta que inicias sesión

    _save_cache(app)

    if "access_token" not in result:
        raise RuntimeError(f"Login falló: {result.get('error_description', result)}")

    return result["access_token"]


if __name__ == "__main__":
    token = get_token()
    print(f"OK -> token obtenido (empieza con {token[:12]}...). Sesión guardada en {CACHE_PATH}")
