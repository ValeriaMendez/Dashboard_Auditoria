"""Dispara en GitHub el workflow "Proceso diario de auditorías" (daily.yml).

Lo corre un Cron Job de Render a las 18:05 hora Lima (23:05 UTC), porque los
horarios programados de GitHub Actions se retrasan o se saltan (ej. 05/10/2026
salió a las 21:48 en vez de las 18:05). Aquí NO se corre el scraper: solo se
le pide a GitHub que lo corra, igual que el botón "Run workflow".

Variables de entorno (Render): GITHUB_TOKEN (el mismo del dashboard, con
permiso Actions: Read and write). Opcionales: GITHUB_REPO, GITHUB_BRANCH.
"""
import json
import os
import sys
import time
import urllib.error
import urllib.request
from datetime import datetime, timezone

REPO = os.environ.get("GITHUB_REPO", "ValeriaMendez/Dashboard_Auditoria")
REF = os.environ.get("GITHUB_BRANCH", "main")
TOKEN = os.environ.get("GITHUB_TOKEN")

if not TOKEN:
    sys.exit("Falta la variable GITHUB_TOKEN en este Cron Job de Render.")

def hay_corrida_reciente() -> bool:
    """True si el proceso diario ya está corriendo o terminó bien en los últimos 45 min.
    Evita que dos disparadores (o un doble clic en "Trigger Run") armen la agenda dos
    veces y se pisen. Una corrida fallida NO bloquea: así se puede reintentar."""
    if os.environ.get("FORZAR") == "1":
        return False
    req = urllib.request.Request(
        f"https://api.github.com/repos/{REPO}/actions/workflows/daily.yml/runs?per_page=5",
        headers={"Authorization": f"Bearer {TOKEN}", "Accept": "application/vnd.github+json",
                 "User-Agent": "entel-audit-render-cron"})
    try:
        with urllib.request.urlopen(req, timeout=20) as r:
            corridas = json.loads(r.read().decode()).get("workflow_runs", [])
    except Exception as e:
        print(f"Aviso: no se pudo revisar corridas anteriores ({e}); se sigue igual.")
        return False
    ahora = datetime.now(timezone.utc)
    for c in corridas:
        creada = datetime.fromisoformat(c["created_at"].replace("Z", "+00:00"))
        minutos = (ahora - creada).total_seconds() / 60
        if minutos <= 45 and (c.get("status") in ("queued", "in_progress", "waiting", "requested", "pending")
                              or c.get("conclusion") == "success"):
            print(f"Ya hay una corrida del proceso diario de hace {minutos:.0f} min "
                  f"({c.get('status')}/{c.get('conclusion')}); no se lanza otra. "
                  f"Para forzarla: variable FORZAR=1.")
            return True
    return False


if hay_corrida_reciente():
    sys.exit(0)

url = f"https://api.github.com/repos/{REPO}/actions/workflows/daily.yml/dispatches"
cuerpo = json.dumps({"ref": REF, "inputs": {"dias_adelante": "1"}}).encode()

for intento in range(1, 4):
    req = urllib.request.Request(url, data=cuerpo, method="POST", headers={
        "Authorization": f"Bearer {TOKEN}",
        "Accept": "application/vnd.github+json",
        "Content-Type": "application/json",
        "User-Agent": "entel-audit-render-cron",
    })
    try:
        with urllib.request.urlopen(req, timeout=20) as r:
            if r.status == 204:
                print("OK: GitHub aceptó la corrida del proceso diario.")
                sys.exit(0)
            print(f"Respuesta inesperada {r.status}")
    except urllib.error.HTTPError as e:
        print(f"Intento {intento}: GitHub respondió {e.code}: {e.read()[:200]!r}")
        if e.code in (401, 403, 404, 422):
            sys.exit(1)  # error de token/permiso/nombre: reintentar no sirve
    except Exception as e:
        print(f"Intento {intento}: {e}")
    time.sleep(10)

sys.exit("No se pudo disparar el proceso diario después de 3 intentos.")
