# -*- coding: utf-8 -*-
"""
aplicar_actualizar_ordenes.py  (Valeria, 09/11/2026)

Instala el boton "Actualizar ordenes" (lee el archivo de SharePoint) SIN tocar "Actualizar info de OFSC".
Correr UNA vez, desde la carpeta del repo:

    cd /d C:\\Users\\usuario\\entel-audit-bot-auto
    python aplicar_actualizar_ordenes.py

Orden de lo que hace (si algo falla antes del paso 3, no se modifica ningun archivo):
  1. RESPALDO de los codigos en  respaldo_codigos\\<fecha_hora>\\  (misma estructura de carpetas) +
     etiqueta de git local  respaldo-antes-ordenes-<fecha_hora>  (para volver con: git checkout <etiqueta> -- <archivo>).
     La carpeta respaldo_codigos\\ se agrega a .git/info/exclude para que NUNCA se suba a GitHub por accidente.
  2. Prepara el cambio en server/app.py en memoria (agrega la constante y la ruta /api/actualizar-ordenes).
     Si no encuentra el lugar exacto, se detiene y te dice que pegar a mano.
  3. Copia los archivos nuevos de la carpeta paquete_actualizar_ordenes\\ al repo y guarda app.py.
  4. Comprueba que todo compila; si algo no compila, deja app.py como estaba.
No sube nada a GitHub: los comandos de git los corres tu al final.
"""
import py_compile
import shutil
import subprocess
import sys
from datetime import datetime
from pathlib import Path

try:
    sys.stdout.reconfigure(errors="replace")
except Exception:
    pass

REPO = Path.cwd()
PAQUETE = Path(__file__).resolve().parent / "paquete_actualizar_ordenes"
APP = REPO / "server" / "app.py"

# Archivos que SI se ven afectados por este cambio y los que conviene tener respaldados antes de cualquier version nueva.
RESPALDAR = [
    "server/app.py", "dashboard/index.html", "dashboard/login.html", "render.yaml",
    "requirements.txt", "requirements-web.txt",
]
RESPALDAR_CARPETAS = [("scraper", "*.py"), ("scripts", "*.py"), (".github/workflows", "*.yml"), ("config", "*.json")]
ARCHIVOS_NUEVOS = [
    ("scraper/actualizar_ordenes.py", "scraper/actualizar_ordenes.py"),
    ("scripts/leer_base_sharepoint.py", "scripts/leer_base_sharepoint.py"),
    (".github/workflows/actualizar_ordenes.yml", ".github/workflows/actualizar_ordenes.yml"),
]

ANCLA_CONSTANTE = 'DAILY_WORKFLOW = "daily.yml"'
ANCLA_RUTA = "def _disparar_agenda(dias_adelante: int):"

BLOQUE_CONSTANTE = '''
# Boton "Actualizar ordenes" (Valeria, 09/11/2026): hace lo mismo que verificar_cortes.yml pero leyendo
# el archivo de SharePoint (base_ofsc_auditoria.xlsx) en vez de entrar a OFSC.
ACTUALIZAR_ORDENES_WORKFLOW = "actualizar_ordenes.yml"'''

BLOQUE_RUTA = '''@app.route("/api/actualizar-ordenes", methods=["POST"])
@requiere_editor
def actualizar_ordenes():
    """Boton "Actualizar ordenes" del dashboard (Valeria, 09/11/2026): igual que "Actualizar info de OFSC"
    (/api/forzar-verificacion, que se queda como esta) pero lee la base de SharePoint en vez de entrar a
    OFSC (scraper/actualizar_ordenes.py, .github/workflows/actualizar_ordenes.yml). Solo actualiza estados,
    ET y ordenes nuevas: no reasigna nada. El resultado se ve cuando GitHub Actions termine (~1 minuto) y
    Render redeploye."""
    ok, mensaje = _disparar_workflow_github(ACTUALIZAR_ORDENES_WORKFLOW, VERIFICAR_CORTES_REF)
    return jsonify({"ok": ok, "mensaje": mensaje}), (200 if ok else 502)


'''


def salir(msg, codigo=1):
    print("\n" + msg)
    sys.exit(codigo)


def git(*args):
    try:
        r = subprocess.run(["git", *args], cwd=REPO, capture_output=True, text=True)
        return r.returncode, (r.stdout + r.stderr).strip()
    except FileNotFoundError:
        return 127, "git no esta instalado o no esta en el PATH"


def respaldar(ts):
    destino = REPO / "respaldo_codigos" / ts
    copiados = 0
    rutas = [REPO / r for r in RESPALDAR]
    for carpeta, patron in RESPALDAR_CARPETAS:
        rutas += sorted((REPO / carpeta).glob(patron)) if (REPO / carpeta).exists() else []
    for origen in rutas:
        if origen.is_file():
            rel = origen.relative_to(REPO)
            (destino / rel).parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(origen, destino / rel)
            copiados += 1
    # que respaldo_codigos\ no se pueda subir por accidente (solo en esta PC, no modifica .gitignore)
    exclude = REPO / ".git" / "info" / "exclude"
    try:
        exclude.parent.mkdir(parents=True, exist_ok=True)
        actual = exclude.read_text(encoding="utf-8") if exclude.exists() else ""
        if "respaldo_codigos/" not in actual:
            exclude.write_text(actual + ("\n" if actual and not actual.endswith("\n") else "") + "respaldo_codigos/\n", encoding="utf-8")
    except Exception as e:
        print(f"  (aviso: no pude agregar respaldo_codigos/ a .git/info/exclude: {e}; no lo agregues con git add)")
    etiqueta = f"respaldo-antes-ordenes-{ts}"
    codigo, salida = git("tag", etiqueta)
    return destino, copiados, (etiqueta if codigo == 0 else None), salida


def preparar_app(texto):
    """Devuelve (texto_nuevo, lo_que_hizo). Respeta el salto de linea del archivo (CRLF/LF)."""
    nl = "\r\n" if "\r\n" in texto else "\n"
    if "ACTUALIZAR_ORDENES_WORKFLOW" in texto and "/api/actualizar-ordenes" in texto:
        return texto, "ya estaba instalado"
    if texto.count(ANCLA_CONSTANTE) != 1 or texto.count(ANCLA_RUTA) != 1:
        return None, "no encontre los puntos de anclaje"
    cambios = []
    if "ACTUALIZAR_ORDENES_WORKFLOW" not in texto:
        texto = texto.replace(ANCLA_CONSTANTE, ANCLA_CONSTANTE + BLOQUE_CONSTANTE.replace("\n", nl))
        cambios.append("constante ACTUALIZAR_ORDENES_WORKFLOW")
    if "/api/actualizar-ordenes" not in texto:
        texto = texto.replace(ANCLA_RUTA, BLOQUE_RUTA.replace("\n", nl) + ANCLA_RUTA)
        cambios.append("ruta /api/actualizar-ordenes")
    return texto, " + ".join(cambios)


def main():
    print("=== Instalar boton 'Actualizar ordenes' ===")
    if not (REPO / ".git").exists() or not APP.exists():
        salir(f"[ERROR] Corre este script desde la carpeta del repo (donde estan .git y server\\app.py).\n        Carpeta actual: {REPO}")
    if not PAQUETE.exists():
        salir(f"[ERROR] No encuentro la carpeta {PAQUETE.name}\\ al lado de este script. Descomprime el zip completo en la carpeta del repo.")
    for origen, _ in ARCHIVOS_NUEVOS:
        if not (PAQUETE / origen).exists():
            salir(f"[ERROR] Falta {PAQUETE.name}\\{origen} en el paquete. Vuelve a descomprimir el zip.")

    # 1) respaldo
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    destino, n, etiqueta, nota_git = respaldar(ts)
    print(f"1) Respaldo: {n} archivos en {destino}")
    print(f"   Etiqueta git: {etiqueta}" if etiqueta else f"   (no se creo etiqueta git: {nota_git})")

    # 2) preparar app.py en memoria
    original = APP.read_bytes()
    try:
        texto = original.decode("utf-8")
    except UnicodeDecodeError:
        salir("[ERROR] server/app.py no esta en UTF-8; no lo toco. El respaldo ya quedo hecho. Avisame.")
    nuevo, que = preparar_app(texto)
    if nuevo is None:
        salir("[ERROR] No encontre en server/app.py las lineas de referencia:\n"
              f"        {ANCLA_CONSTANTE}\n        {ANCLA_RUTA}\n"
              "        No se modifico NINGUN archivo (solo quedo el respaldo). Pegalo a mano:\n"
              "        1) debajo de la linea DAILY_WORKFLOW = \"daily.yml\" agrega:\n"
              "           ACTUALIZAR_ORDENES_WORKFLOW = \"actualizar_ordenes.yml\"\n"
              "        2) justo antes de 'def _disparar_agenda(' pega el bloque de paquete_actualizar_ordenes\\bloque_app_py.txt")
    print(f"2) server/app.py: {que}")

    # 3) escribir
    for origen, dest in ARCHIVOS_NUEVOS:
        d = REPO / dest
        d.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(PAQUETE / origen, d)
        print(f"3) Copiado: {dest}")
    if nuevo != texto:
        APP.write_bytes(nuevo.encode("utf-8"))

    # 4) comprobar que compila
    try:
        for f in [APP] + [REPO / d for _, d in ARCHIVOS_NUEVOS if d.endswith(".py")]:
            py_compile.compile(str(f), doraise=True, cfile=str(REPO / "respaldo_codigos" / f"_chk_{f.name}c"))
    except py_compile.PyCompileError as e:
        APP.write_bytes(original)
        salir(f"[ERROR] Algo no compila ({e}). Deje server/app.py como estaba. Avisame con este mensaje.")
    print("4) Todo compila.")

    print("\n" + "=" * 70)
    print(" LISTO. Nada se subio a GitHub todavia. Revisa y sube asi:")
    print("=" * 70)
    print("  git status --short")
    print("  git diff --stat server/app.py")
    print("  git add server/app.py scraper/actualizar_ordenes.py scripts/leer_base_sharepoint.py .github/workflows/actualizar_ordenes.yml")
    print('  git commit -m "Boton Actualizar ordenes: lee el archivo de SharePoint"')
    print("  git pull --rebase --autostash origin main")
    print("  git push origin main")
    print("\n  Para volver atras un archivo:  git checkout " + (etiqueta or "<etiqueta>") + " -- server/app.py")
    print("  Copias completas en: " + str(destino))


if __name__ == "__main__":
    main()
