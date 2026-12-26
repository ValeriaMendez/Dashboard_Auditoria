#!/usr/bin/env python3
"""
server/app.py
--------------
Servidor chico para publicar dashboard/ en Render como sitio web, protegido
con usuario/contraseña (HTTP Basic Auth) -- porque el dashboard trae datos
reales de clientes (nombres, direcciones) y no debe quedar abierto a
cualquiera que tenga el link.

No corre ningún scraper ni procesa ningún Excel -- eso lo sigue haciendo
GitHub Actions (.github/workflows/daily.yml), que además de generar la
asignación del día ya sube dashboard/data/latest.json al propio repo. Este
servidor solo sirve los archivos de dashboard/ tal cual están en el repo en
cada momento.

Credenciales: se leen de las variables de entorno DASHBOARD_USER y
DASHBOARD_PASS -- se configuran directo en el panel de Render (nunca en
este archivo ni en GitHub). Si no están configuradas, el servidor rechaza
todas las peticiones (nunca queda "abierto por accidente" por olvidar
configurarlas).

Uso local (prueba):
    DASHBOARD_USER=valeria DASHBOARD_PASS=algo python server/app.py

En Render corre con gunicorn (ver render.yaml): gunicorn server.app:app

Reasignaciones compartidas (Valeria, 09/09/2026): antes, cuando alguien
reasignaba una actividad en la pestaña "Asignaciones de hoy", el cambio
quedaba guardado solo en el navegador de esa persona (localStorage) -- nadie
más lo veía. Ahora el dashboard (dashboard/index.html, funciones
guardarReasignacionesCompartidas/cargarReasignacionesCompartidas) además le
manda el cambio a este servidor (ver /api/reasignaciones abajo), que lo
guarda para TODOS: primero en disco local (para que se vea al toque, sin
esperar un redeploy) y después lo sube al propio repo de GitHub
(dashboard/data/reasignaciones.json) para que sobreviva un redeploy de
Render (el disco de Render se borra en cada deploy -- sin este paso, el
cambio se perdería la próxima vez que Render vuelva a publicar). Para subir
a GitHub hace falta la variable de entorno GITHUB_TOKEN (Personal Access
Token con permiso "Contents: Read and write", SOLO sobre este repo) -- se
configura en el panel de Render, nunca en este archivo ni en GitHub.

Botón "Forzar lectura de OFSC" (Valeria, 17/09/2026): el botón del dashboard
dispara, vía la API de GitHub, el mismo workflow que ya corre solo a las
8:30am y 12pm (.github/workflows/verificar_cortes.yml -- revisa si alguna
actividad de HOY se canceló/suspendió y reasigna sola el hueco; NO recalcula
la agenda de mañana ni la asignación completa). Ver /api/forzar-verificacion
abajo. Importante: esto necesita que el MISMO GITHUB_TOKEN de arriba tenga
ADEMÁS el permiso "Actions: Read and write" (un token con solo "Contents"
puede subir archivos pero no puede arrancar workflows) -- si el botón falla
con un error 403/404 de GitHub, revisa el permiso del token en GitHub
(Settings del token -> Repository permissions -> Actions).
"""
from __future__ import annotations

import base64
import hashlib
import hmac
import json
import os
import re
import time
import unicodedata
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo
from functools import wraps
from pathlib import Path
from urllib.parse import quote

import requests
from flask import Flask, Response, g, jsonify, redirect, request, send_from_directory, session
from werkzeug.security import check_password_hash, generate_password_hash

ROOT = Path(__file__).resolve().parent.parent
# Versión de portafolio: se publica dashboard_demo/, que solo contiene
# datos ficticios.
DASHBOARD_DIR = ROOT / "dashboard_demo"

# static_folder=None: antes Flask servía dashboard/ solo, SIN pedir login (por ejemplo
# /data/latest.json o /index.html quedaban abiertos). Ahora todo archivo pasa por
# las rutas de abajo, que sí exigen sesión (salvo login.html y visitas.js).
app = Flask(__name__, static_folder=None)

SUPERVISORES_NOMBRES = {"Nicolas Prado", "Ivan Montes", "Hugo Rivas",
                        "Tomas Quiroz", "Emilio Lagos", "Adrian Solis"}

# ---------- reasignaciones compartidas ----------
GITHUB_REPO = os.environ.get("GITHUB_REPO", "ValeriaMendez/Dashboard_Auditoria")
GITHUB_TOKEN = os.environ.get("GITHUB_TOKEN")
REASIGNACIONES_RUTA_REPO = "dashboard_demo/data/reasignaciones.json"
REASIGNACIONES_RUTA_LOCAL = DASHBOARD_DIR / "data" / "reasignaciones.json"
BLOQUES_RUTA_REPO = "dashboard_demo/data/bloques_agenda.json"
BLOQUES_RUTA_LOCAL = DASHBOARD_DIR / "data" / "bloques_agenda.json"

# ---------- forzar workflow de GitHub Actions desde el botón del dashboard ----------
VERIFICAR_CORTES_WORKFLOW = "verificar_cortes.yml"
VERIFICAR_CORTES_REF = os.environ.get("GITHUB_BRANCH", "main")
# Botón "Actualizar agenda de hoy" (01/10/2026): dispara el proceso diario
# completo (daily.yml) pero con dias_adelante=0, o sea la agenda de HOY.
DAILY_WORKFLOW = "daily.yml"
# Boton "Actualizar ordenes" (Valeria, 09/11/2026): hace lo mismo que verificar_cortes.yml pero leyendo
# el archivo de SharePoint (base_ofsc_auditoria.xlsx) en vez de entrar a OFSC.
ACTUALIZAR_ORDENES_WORKFLOW = "actualizar_ordenes.yml"
# Botón "Actualizar auditorías": procesa base_auditoria desde SharePoint y
# vuelve a generar dashboard/data/formulario_auditoria.json. Se permite
# configurar otro nombre desde Render por si el workflow fue creado con un
# nombre distinto, sin tener que volver a modificar el código.
ACTUALIZAR_BASE_AUDITORIA_WORKFLOW = os.environ.get(
    "ACTUALIZAR_BASE_AUDITORIA_WORKFLOW", "actualizar_base_auditoria.yml"
)


def _credenciales_configuradas() -> tuple[str, str] | None:
    usuario = os.environ.get("DASHBOARD_USER")
    clave = os.environ.get("DASHBOARD_PASS")
    if not usuario or not clave:
        return None
    return usuario, clave


# ---------- usuarios y sesiones (Valeria, 05/10/2026) ----------
# Cada persona entra con su usuario y contraseña (pantalla /login.html) y
# queda con una sesión (cookie firmada, 7 días). Roles:
#   admin  -> todo, y administra usuarios (pantalla "Usuarios" del dashboard)
#   editor -> ve sus páginas y puede reasignar / actualizar agenda / editar instalaciones
#   lector -> solo ve sus páginas, sin botones de acción
# Cada editor/lector tiene además una lista de PÁGINAS permitidas
# (resumen, asignaciones, especialistas, criterios, mapa). El admin ve todas.
# Un usuario con "sin_clave": true en server/usuarios.json entra solo con su nombre, sin
# contraseña. Es para visitantes: siempre es lector, sin acciones, y no puede modificar nada.
# La cuenta principal es la de las variables DASHBOARD_USER / DASHBOARD_PASS de
# Render: siempre es admin y nunca se puede borrar ni bloquear desde el
# dashboard (así nadie se queda sin acceso por un error).
# Los demás usuarios se guardan en server/usuarios.json (con la contraseña
# encriptada, nunca en texto) y se respaldan en el repo igual que las
# reasignaciones. server/ NO se publica como sitio (solo dashboard/ se sirve).
ROLES = ("admin", "editor", "lector")
ACCIONES_ROL = (
    "actualizar_ordenes", "actualizar_auditorias", "actualizar_ofsc",
    "agenda_hoy", "agenda_sharepoint", "agenda_ofsc",
)
# Conservar los permisos actuales de quienes ya existen si aún no se configura la matriz.
ACCIONES_PREDETERMINADAS = {
    "admin": list(ACCIONES_ROL), "editor": list(ACCIONES_ROL[:3]), "lector": [],
}


def _acciones_validas(lista):
    if not isinstance(lista, list):
        return []
    return [accion for accion in ACCIONES_ROL if accion in lista]


def _acciones_del_rol(rol: str, datos: dict | None = None) -> list[str]:
    if rol == "admin":
        return list(ACCIONES_ROL)
    if datos is None:
        datos = _leer_usuarios()
    configuracion = datos.get("acciones_roles", {})
    if isinstance(configuracion, dict) and rol in configuracion:
        return _acciones_validas(configuracion[rol])
    return list(ACCIONES_PREDETERMINADAS.get(rol, []))
PAGINAS = ("resumen", "dia", "asignaciones", "especialistas", "criterios", "criterios-sup", "mapa")
USUARIOS_RUTA_REPO = "server/usuarios.json"
USUARIOS_RUTA_LOCAL = ROOT / "server" / "usuarios.json"
RE_USUARIO = re.compile(r"[a-z0-9._-]{3,30}")

_creds0 = _credenciales_configuradas()
app.secret_key = os.environ.get("SECRET_KEY") or hashlib.sha256(
    ("audit-dashboard|" + (_creds0[0] + "|" + _creds0[1] if _creds0 else "sin-configurar")).encode("utf-8")
).hexdigest()
app.config.update(
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=bool(os.environ.get("RENDER")),
    PERMANENT_SESSION_LIFETIME=timedelta(days=7),
)

_intentos_fallidos: dict[str, list[float]] = {}


def _leer_usuarios() -> dict:
    if USUARIOS_RUTA_LOCAL.exists():
        try:
            datos = json.loads(USUARIOS_RUTA_LOCAL.read_text(encoding="utf-8"))
            if isinstance(datos.get("usuarios"), dict):
                return datos
        except Exception:
            pass
    return {"usuarios": {}}


def _guardar_usuarios(datos: dict) -> tuple[bool, str]:
    USUARIOS_RUTA_LOCAL.parent.mkdir(parents=True, exist_ok=True)
    USUARIOS_RUTA_LOCAL.write_text(json.dumps(datos, ensure_ascii=False, indent=2), encoding="utf-8")
    return _commitear_json_a_github(USUARIOS_RUTA_REPO, datos, "data: actualizar usuarios (gestión de usuarios)")


def _es_principal(usuario: str) -> bool:
    creds = _credenciales_configuradas()
    return bool(creds) and usuario.lower() == creds[0].lower()


def _es_sin_clave(u: dict | None) -> bool:
    return bool(u) and u.get("sin_clave") is True


def _paginas_validas(lista) -> list[str]:
    if not isinstance(lista, list):
        return []
    return [p for p in PAGINAS if p in lista]


def _perfil(usuario: str) -> dict | None:
    """Datos públicos del usuario (sin contraseña) o None si no existe / está bloqueado."""
    if _es_principal(usuario):
        creds = _credenciales_configuradas()
        return {"usuario": creds[0], "nombre": "Cuenta principal", "rol": "admin",
                "alcance": "todos", "paginas": list(PAGINAS), "acciones": _acciones_del_rol("admin"), "principal": True, "activo": True}
    u = _leer_usuarios()["usuarios"].get(usuario.lower())
    if not u or not u.get("activo", True):
        return None
    sin_clave = _es_sin_clave(u)
    rol = u.get("rol") if u.get("rol") in ROLES and not sin_clave else "lector"
    paginas = list(PAGINAS) if rol == "admin" else _paginas_validas(u.get("paginas"))
    return {"usuario": usuario.lower(), "nombre": u.get("nombre") or usuario, "rol": rol,
            "alcance": u.get("alcance") if (rol == "editor" and u.get("alcance") in ("supervisores", "inspectores")) else "todos",
            "paginas": paginas, "acciones": [] if sin_clave else _acciones_del_rol(rol),
            "principal": False, "sin_clave": sin_clave, "activo": True}


def _validar_credenciales(usuario: str, clave: str) -> dict | None:
    usuario = (usuario or "").strip()
    if not usuario:
        return None
    if not _es_principal(usuario) and _es_sin_clave(_leer_usuarios()["usuarios"].get(usuario.lower())):
        return _perfil(usuario)
    if not clave:
        return None
    creds = _credenciales_configuradas()
    if creds and usuario.lower() == creds[0].lower():
        ok = hmac.compare_digest(clave.encode("utf-8"), creds[1].encode("utf-8"))
        return _perfil(usuario) if ok else None
    u = _leer_usuarios()["usuarios"].get(usuario.lower())
    if not u:
        # Gasta tiempo igual para no delatar qué usuarios existen.
        check_password_hash(generate_password_hash("x"), clave)
        return None
    if not check_password_hash(u.get("hash", ""), clave):
        return None
    return _perfil(usuario)


def _usuario_actual() -> dict | None:
    nombre = session.get("u")
    if nombre and float(session.get("t", 0)) < float(_leer_usuarios().get("sesiones_desde", 0)):
        session.clear()  # el administrador cerró todas las sesiones después de que esta se abrió
        nombre = None
    if nombre:
        perfil = _perfil(nombre)
        if perfil:
            return perfil
        session.clear()
    auth = request.authorization  # compatibilidad: HTTP Basic con un usuario válido
    if auth and auth.username:
        return _validar_credenciales(auth.username, auth.password or "")
    return None


def _ip_cliente() -> str:
    return (request.headers.get("X-Forwarded-For", request.remote_addr or "") or "").split(",")[0].strip()


def _sin_acceso(api: bool):
    if api:
        return jsonify({"ok": False, "mensaje": "Sesión vencida. Vuelve a iniciar sesión."}), 401
    siguiente = request.full_path.rstrip("?") if request.path not in ("/", "") else "/"
    return redirect("/login.html?next=" + quote(siguiente, safe="/"))


def _configurado() -> bool:
    return _credenciales_configuradas() is not None or bool(_leer_usuarios()["usuarios"])


def requiere_login(vista):
    @wraps(vista)
    def envoltura(*args, **kwargs):
        if not _configurado():
            return Response(
                "El dashboard no tiene usuario/contraseña configurados todavía "
                "(faltan las variables de entorno DASHBOARD_USER / DASHBOARD_PASS "
                "en Render) -- por seguridad, se bloquea el acceso hasta que se "
                "configuren.",
                status=503,
                mimetype="text/plain",
            )
        perfil = _usuario_actual()
        if perfil is None:
            return _sin_acceso(request.path.startswith("/api/"))
        if perfil.get("sin_clave") and request.method not in ("GET", "HEAD", "OPTIONS"):
            return jsonify({"ok": False, "mensaje": "Este usuario es de solo lectura."}), 403
        g.perfil = perfil
        return vista(*args, **kwargs)

    return envoltura


def requiere_rol(*roles):
    def deco(vista):
        @wraps(vista)
        @requiere_login
        def envoltura(*args, **kwargs):
            if g.perfil["rol"] not in roles:
                return jsonify({"ok": False, "mensaje": "Tu usuario no tiene permiso para esta acción."}), 403
            return vista(*args, **kwargs)

        return envoltura

    return deco


def requiere_accion(accion):
    if accion not in ACCIONES_ROL:
        raise ValueError("Acción desconocida")

    def deco(vista):
        @wraps(vista)
        @requiere_login
        def envoltura(*args, **kwargs):
            if accion not in g.perfil["acciones"]:
                return jsonify({"ok": False, "mensaje": "Tu rol no tiene permiso para esta acción."}), 403
            return vista(*args, **kwargs)
        return envoltura
    return deco


requiere_editor = requiere_rol("admin", "editor")
requiere_admin = requiere_rol("admin")


@app.route("/api/login", methods=["POST"])
def api_login():
    payload = request.get_json(silent=True) or {}
    usuario = str(payload.get("usuario", "")).strip()
    clave = str(payload.get("clave", ""))
    clave_bloqueo = _ip_cliente() + "|" + usuario.lower()
    ahora = time.time()
    recientes = [t for t in _intentos_fallidos.get(clave_bloqueo, []) if ahora - t < 600]
    if len(recientes) >= 5:
        return jsonify({"ok": False, "mensaje": "Demasiados intentos. Espera 10 minutos e inténtalo de nuevo."}), 429
    perfil = _validar_credenciales(usuario, clave)
    if perfil is None:
        recientes.append(ahora)
        _intentos_fallidos[clave_bloqueo] = recientes
        return jsonify({"ok": False, "mensaje": "Usuario o contraseña incorrectos."}), 401
    _intentos_fallidos.pop(clave_bloqueo, None)
    session.clear()
    session["u"] = perfil["usuario"]
    session["t"] = time.time()
    session.permanent = True
    return jsonify({"ok": True, "perfil": perfil})


@app.route("/api/logout", methods=["POST"])
def api_logout():
    session.clear()
    return jsonify({"ok": True})


@app.route("/api/me", methods=["GET"])
@requiere_login
def api_me():
    return jsonify({"ok": True, "perfil": g.perfil})


@app.route("/api/cambiar-clave", methods=["POST"])
@requiere_login
def api_cambiar_clave():
    if g.perfil["principal"]:
        return jsonify({"ok": False, "mensaje": "La cuenta principal cambia su contraseña en Render (variable DASHBOARD_PASS)."}), 400
    payload = request.get_json(silent=True) or {}
    actual, nueva = str(payload.get("actual", "")), str(payload.get("nueva", ""))
    if len(nueva) < 8:
        return jsonify({"ok": False, "mensaje": "La nueva contraseña debe tener al menos 8 caracteres."}), 400
    datos = _leer_usuarios()
    u = datos["usuarios"].get(g.perfil["usuario"])
    if not u or not check_password_hash(u.get("hash", ""), actual):
        return jsonify({"ok": False, "mensaje": "La contraseña actual no es correcta."}), 400
    u["hash"] = generate_password_hash(nueva)
    ok, mensaje = _guardar_usuarios(datos)
    return jsonify({"ok": True, "respaldo": ok, "mensaje": "Contraseña cambiada." if ok else "Contraseña cambiada, pero no se pudo respaldar en GitHub: " + mensaje})


@app.route("/api/usuarios", methods=["GET"])
@requiere_admin
def api_usuarios_listar():
    lista = []
    creds = _credenciales_configuradas()
    if creds:
        lista.append(_perfil(creds[0]))
    for nombre in sorted(_leer_usuarios()["usuarios"]):
        u = _leer_usuarios()["usuarios"][nombre]
        rol = u.get("rol") if u.get("rol") in ROLES and not _es_sin_clave(u) else "lector"
        lista.append({"usuario": nombre, "nombre": u.get("nombre") or nombre, "rol": rol,
                      "alcance": u.get("alcance") if (rol == "editor" and u.get("alcance") in ("supervisores", "inspectores")) else "todos",
                      "paginas": list(PAGINAS) if rol == "admin" else _paginas_validas(u.get("paginas")),
                      "principal": False, "activo": bool(u.get("activo", True))})
    return jsonify({"ok": True, "usuarios": lista, "paginas": list(PAGINAS),
                    "acciones_roles": {rol: _acciones_del_rol(rol) for rol in ROLES}})


@app.route("/api/usuarios", methods=["POST"])
@requiere_admin
def api_usuarios_guardar():
    """Crea o edita un usuario. Cuerpo: {usuario, nombre, rol, paginas[], activo, clave?}.
    La contraseña es obligatoria al crear; al editar solo se cambia si viene."""
    p = request.get_json(silent=True) or {}
    usuario = str(p.get("usuario", "")).strip().lower()
    if not RE_USUARIO.fullmatch(usuario):
        return jsonify({"ok": False, "mensaje": "El usuario debe tener 3 a 30 caracteres: letras minúsculas, números, punto, guion o guion bajo."}), 400
    if _es_principal(usuario):
        return jsonify({"ok": False, "mensaje": "La cuenta principal no se edita desde aquí (se maneja en Render)."}), 400
    rol = str(p.get("rol", ""))
    if rol not in ROLES:
        return jsonify({"ok": False, "mensaje": "Rol inválido."}), 400
    activo = bool(p.get("activo", True))
    if usuario == g.perfil["usuario"] and (not activo or rol != "admin"):
        return jsonify({"ok": False, "mensaje": "No puedes quitarte tu propio acceso de administrador."}), 400
    paginas = list(PAGINAS) if rol == "admin" else _paginas_validas(p.get("paginas"))
    if rol != "admin" and not paginas:
        return jsonify({"ok": False, "mensaje": "Marca al menos una página para este usuario."}), 400
    clave = str(p.get("clave", ""))
    datos = _leer_usuarios()
    existente = datos["usuarios"].get(usuario)
    if existente is None and len(clave) < 8:
        return jsonify({"ok": False, "mensaje": "La contraseña es obligatoria (mínimo 8 caracteres)."}), 400
    if clave and len(clave) < 8:
        return jsonify({"ok": False, "mensaje": "La contraseña debe tener al menos 8 caracteres."}), 400
    if _es_sin_clave(existente) and rol != "lector" and not clave:
        return jsonify({"ok": False, "mensaje": "Este usuario entra sin contraseña y solo puede ser Lector. Para darle otro rol, asígnale una contraseña."}), 400
    nuevo = dict(existente or {})
    nuevo.update({"nombre": str(p.get("nombre", "")).strip()[:60] or usuario, "rol": rol,
                  "paginas": paginas, "activo": activo,
                  "alcance": p.get("alcance") if (rol == "editor" and p.get("alcance") in ("supervisores", "inspectores")) else "todos"})
    if clave:
        nuevo["hash"] = generate_password_hash(clave)
        nuevo.pop("sin_clave", None)
    datos["usuarios"][usuario] = nuevo
    ok, mensaje = _guardar_usuarios(datos)
    return jsonify({"ok": True, "respaldo": ok, "mensaje": "Guardado." if ok else "Guardado, pero no se pudo respaldar en GitHub (se perdería en el próximo deploy): " + mensaje})


@app.route("/api/roles/acciones", methods=["POST"])
@requiere_admin
def api_roles_acciones_guardar():
    payload = request.get_json(silent=True) or {}
    configuracion = payload.get("acciones_roles")
    if not isinstance(configuracion, dict) or set(configuracion) != {"editor", "lector"}:
        return jsonify({"ok": False, "mensaje": "Configuración de roles inválida."}), 400
    for rol in ("editor", "lector"):
        lista = configuracion[rol]
        if not isinstance(lista, list) or any(a not in ACCIONES_ROL for a in lista):
            return jsonify({"ok": False, "mensaje": "Permisos inválidos para " + rol + "."}), 400
    datos = _leer_usuarios()
    datos["acciones_roles"] = {rol: _acciones_validas(configuracion[rol]) for rol in ("editor", "lector")}
    ok, mensaje = _guardar_usuarios(datos)
    return jsonify({"ok": True, "respaldo": ok, "acciones_roles": datos["acciones_roles"],
                    "mensaje": "Permisos guardados." if ok else "Permisos guardados, pero no se pudo respaldar en GitHub (se perderían en el próximo deploy): " + mensaje})


@app.route("/api/usuarios/eliminar", methods=["POST"])
@requiere_admin
def api_usuarios_eliminar():
    usuario = str((request.get_json(silent=True) or {}).get("usuario", "")).strip().lower()
    if _es_principal(usuario) or usuario == g.perfil["usuario"]:
        return jsonify({"ok": False, "mensaje": "No se puede eliminar la cuenta principal ni tu propio usuario."}), 400
    datos = _leer_usuarios()
    if usuario not in datos["usuarios"]:
        return jsonify({"ok": False, "mensaje": "Ese usuario no existe."}), 404
    del datos["usuarios"][usuario]
    ok, mensaje = _guardar_usuarios(datos)
    return jsonify({"ok": True, "respaldo": ok, "mensaje": "Eliminado." if ok else "Eliminado, pero no se pudo respaldar en GitHub: " + mensaje})


@app.route("/api/cerrar-sesiones", methods=["POST"])
@requiere_admin
def api_cerrar_sesiones():
    """Cierra TODAS las sesiones abiertas (incluida la tuya): guarda la hora
    actual y toda sesión iniciada antes de esa hora deja de valer. Cada
    persona tendrá que volver a ingresar con su usuario y contraseña."""
    datos = _leer_usuarios()
    datos["sesiones_desde"] = time.time()
    ok, mensaje = _guardar_usuarios(datos)
    return jsonify({"ok": True, "respaldo": ok, "mensaje": "Todas las sesiones fueron cerradas." if ok else "Sesiones cerradas, pero no se pudo respaldar en GitHub (se perdería en el próximo deploy): " + mensaje})


@app.route("/login.html")
@app.route("/login")
def pagina_login():
    return send_from_directory(DASHBOARD_DIR, "login.html")


@app.route("/visitas.js")
def contador_visitas():
    """Contador de visitas: público porque también lo usa la pantalla de ingreso."""
    return send_from_directory(DASHBOARD_DIR, "visitas.js")


def _leer_reasignaciones_local() -> dict:
    """{ "<fecha YYYY-MM-DD>": {ot: auditor|null, ...}, ... } -- un solo
    archivo con todas las fechas, para no llenar el repo de archivitos."""
    if REASIGNACIONES_RUTA_LOCAL.exists():
        try:
            return json.loads(REASIGNACIONES_RUTA_LOCAL.read_text(encoding="utf-8"))
        except Exception:
            return {}
    return {}


def _guardar_reasignaciones_local(datos: dict) -> None:
    REASIGNACIONES_RUTA_LOCAL.parent.mkdir(parents=True, exist_ok=True)
    REASIGNACIONES_RUTA_LOCAL.write_text(
        json.dumps(datos, ensure_ascii=False, indent=2), encoding="utf-8"
    )


# Lectura "fresca" (Valeria, 21/10/2026): cada commit a GitHub hacia que Render redesplegara y el servidor
# arrancara con una copia VIEJA de reasignaciones.json; si en ese momento alguien guardaba otro cambio, se
# subia esa copia vieja y se perdian los cambios intermedios (las asignaciones "se revertian"). Ahora, antes
# de mezclar un cambio, se lee la version publicada en GitHub y se parte de ella. Ademas los commits de
# reasignaciones llevan "[skip render]" para que ya no reinicien el servidor.
_FRESCO = {"t": 0.0, "datos": None}


def _leer_reasignaciones_fresco(max_edad: float = 0.0) -> dict:
    local = _leer_reasignaciones_local()
    if not GITHUB_TOKEN:
        return local
    if max_edad and _FRESCO["datos"] is not None and (time.time() - _FRESCO["t"]) < max_edad:
        return _FRESCO["datos"]
    try:
        url = f"https://api.github.com/repos/{GITHUB_REPO}/contents/{REASIGNACIONES_RUTA_REPO}?ref={VERIFICAR_CORTES_REF}"
        resp = requests.get(url, headers={"Authorization": f"Bearer {GITHUB_TOKEN}",
                                          "Accept": "application/vnd.github+json"}, timeout=10)
        if resp.status_code == 200:
            datos = json.loads(base64.b64decode(resp.json()["content"]).decode("utf-8"))
            if isinstance(datos, dict):
                n_log = lambda d: len(d.get("_log") or []) if isinstance(d.get("_log"), list) else 0
                if n_log(local) > n_log(datos):
                    # El disco local tiene cambios que GitHub aun no recibio (commit fallido o pendiente): no se pisan.
                    return local
                if datos != local:
                    _guardar_reasignaciones_local(datos)
                _FRESCO.update(t=time.time(), datos=datos)
                return datos
    except Exception:
        pass
    return local


INSTALACIONES_MES_RUTA_REPO = "dashboard_demo/data/instalaciones_por_mes.json"
INSTALACIONES_MES_RUTA_LOCAL = DASHBOARD_DIR / "data" / "instalaciones_por_mes.json"


def _commitear_reasignaciones_a_github(datos: dict) -> tuple[bool, str]:
    return _commitear_json_a_github(
        REASIGNACIONES_RUTA_REPO, datos, "data: actualizar reasignaciones manuales (dashboard) [skip render]"
    )


def _commitear_json_a_github(ruta_repo: str, datos: dict, mensaje_commit: str) -> tuple[bool, str]:
    """Sube dashboard/data/reasignaciones.json al repo vía la API de
    Contents de GitHub, para que la reasignación sobreviva a un redeploy de
    Render. Devuelve (ok, mensaje) -- nunca lanza excepción, para que un
    problema de red/token no tumbe la petición del navegador (el cambio ya
    quedó guardado en disco local de todos modos, ver _guardar_reasignaciones_local)."""
    if not GITHUB_TOKEN:
        return False, "Falta la variable de entorno GITHUB_TOKEN en Render."

    url = f"https://api.github.com/repos/{GITHUB_REPO}/contents/{ruta_repo}"
    headers = {
        "Authorization": f"Bearer {GITHUB_TOKEN}",
        "Accept": "application/vnd.github+json",
    }
    contenido_b64 = base64.b64encode(
        json.dumps(datos, ensure_ascii=False, indent=2).encode("utf-8")
    ).decode("ascii")
    cuerpo = {
        "message": mensaje_commit,
        "content": contenido_b64,
    }

    try:
        # Hace falta el "sha" del archivo actual para poder actualizarlo --
        # si el archivo no existe todavía en el repo (primera vez), se crea
        # sin sha (GitHub responde 404, lo tratamos como "no hay sha").
        resp_get = requests.get(url, headers=headers, timeout=15)
        if resp_get.status_code == 200:
            cuerpo["sha"] = resp_get.json().get("sha")
        elif resp_get.status_code != 404:
            return False, f"No se pudo leer el archivo actual de GitHub (status {resp_get.status_code})."

        resp_put = requests.put(url, headers=headers, json=cuerpo, timeout=15)
        if resp_put.status_code in (200, 201):
            return True, "OK"

        if resp_put.status_code == 409:
            # Alguien más guardó casi al mismo tiempo (el "sha" ya quedó
            # viejo) -- reintenta una sola vez con el sha más fresco.
            resp_get2 = requests.get(url, headers=headers, timeout=15)
            if resp_get2.status_code == 200:
                cuerpo["sha"] = resp_get2.json().get("sha")
                resp_put2 = requests.put(url, headers=headers, json=cuerpo, timeout=15)
                if resp_put2.status_code in (200, 201):
                    return True, "OK (reintento tras choque)"
            return False, "Choque al guardar (otro cambio casi al mismo tiempo) -- vuelve a intentar."

        return False, f"GitHub respondió {resp_put.status_code}: {resp_put.text[:300]}"
    except requests.RequestException as e:
        return False, f"No se pudo conectar con GitHub: {e}"


def _disparar_workflow_github(nombre_archivo_workflow: str, ref: str, inputs: dict | None = None) -> tuple[bool, str]:
    """Le pide a la API de GitHub que arranque un workflow ya existente
    (evento "workflow_dispatch", que los .yml de este repo ya tienen
    habilitado -- no hay que tocar nada ahí). GitHub no corre el workflow al
    instante: lo encola y normalmente tarda uno o dos minutos en arrancar.
    Devuelve (ok, mensaje) -- nunca lanza excepción, mismo criterio que
    _commitear_reasignaciones_a_github de arriba."""
    if not GITHUB_TOKEN:
        return False, "Falta la variable de entorno GITHUB_TOKEN en Render."

    url = (
        f"https://api.github.com/repos/{GITHUB_REPO}/actions/workflows/"
        f"{nombre_archivo_workflow}/dispatches"
    )
    headers = {
        "Authorization": f"Bearer {GITHUB_TOKEN}",
        "Accept": "application/vnd.github+json",
    }
    try:
        cuerpo = {"ref": ref}
        if inputs:
            cuerpo["inputs"] = inputs
        resp = requests.post(url, headers=headers, json=cuerpo, timeout=15)
        if resp.status_code == 204:
            return True, "OK"
        if resp.status_code == 422 and inputs:
            return False, (
                "GitHub no aceptó el parámetro del workflow (422): falta agregar el campo "
                "'dias_adelante' en workflow_dispatch de .github/workflows/daily.yml."
            )
        if resp.status_code in (401, 403):
            return False, (
                f"GitHub rechazó el pedido (status {resp.status_code}) -- el GITHUB_TOKEN "
                "probablemente no tiene el permiso \"Actions: Read and write\" (revisa el "
                "token en GitHub: Settings -> Developer settings -> el token -> Repository "
                "permissions -> Actions)."
            )
        if resp.status_code == 404:
            return False, (
                f"GitHub no encontró el workflow '{nombre_archivo_workflow}' en la rama "
                f"'{ref}' del repo {GITHUB_REPO} (status 404)."
            )
        return False, f"GitHub respondió {resp.status_code}: {resp.text[:300]}"
    except requests.RequestException as e:
        return False, f"No se pudo conectar con GitHub: {e}"


@app.route("/api/forzar-verificacion", methods=["POST"])
@requiere_accion("actualizar_ofsc")
def forzar_verificacion():
    """Botón "⚡ Forzar lectura de OFSC" del dashboard (Valeria, 17/09/2026):
    dispara ahora mismo el mismo chequeo de cancelaciones/suspensiones que ya
    corre solo a las 8:30am y 12pm (scraper/verificar_cortes.py). No recalcula
    la agenda de mañana ni la asignación completa -- solo tapa huecos
    puntuales de actividades de HOY que se cancelaron/suspendieron. El
    resultado se ve en el dashboard recién cuando GitHub Actions termine de
    correrlo y Render redeploye (uno o pocos minutos), no al instante."""
    ok, mensaje = _disparar_workflow_github(VERIFICAR_CORTES_WORKFLOW, VERIFICAR_CORTES_REF)
    return jsonify({"ok": ok, "mensaje": mensaje}), (200 if ok else 502)


@app.route("/api/actualizar-ordenes", methods=["POST"])
@requiere_accion("actualizar_ordenes")
def actualizar_ordenes():
    """Boton "Actualizar ordenes" del dashboard (Valeria, 09/11/2026): igual que "Actualizar info de OFSC"
    (/api/forzar-verificacion, que se queda como esta) pero lee la base de SharePoint en vez de entrar a
    OFSC (scraper/actualizar_ordenes.py, .github/workflows/actualizar_ordenes.yml). Solo actualiza estados,
    ET y ordenes nuevas: no reasigna nada. El resultado se ve cuando GitHub Actions termine (~1 minuto) y
    Render redeploye."""
    ok, mensaje = _disparar_workflow_github(ACTUALIZAR_ORDENES_WORKFLOW, VERIFICAR_CORTES_REF)
    return jsonify({"ok": ok, "mensaje": mensaje}), (200 if ok else 502)


@app.route("/api/actualizar-base-auditoria", methods=["POST"])
@requiere_accion("actualizar_auditorias")
def actualizar_base_auditoria():
    """Botón "Actualizar auditorías" del dashboard.

    Dispara el workflow que descarga/procesa base_auditoria de SharePoint y
    publica dashboard/data/formulario_auditoria.json. Las asignaciones de la
    agenda y las reasignaciones manuales no se modifican.
    """
    ok, mensaje = _disparar_workflow_github(
        ACTUALIZAR_BASE_AUDITORIA_WORKFLOW, VERIFICAR_CORTES_REF
    )
    return jsonify({"ok": ok, "mensaje": mensaje}), (200 if ok else 502)


def _disparar_agenda(dias_adelante: int):
    """Arma la agenda (hoy = 0, mañana = 1) con el proceso diario completo. Si esa fecha YA tiene
    cambios manuales, primero avisa (409 + requiere_confirmacion) y solo si el usuario confirma
    (forzar=true) se regenera: en ese caso se descartan sus cambios manuales y queda anotado en el
    registro (Valeria, 20/10/2026: "deberia existir un aviso para asegurar que realmente se quiere
    mover la asignacion existente"). Sin cambios manuales corre normal, sin preguntar."""
    payload = request.get_json(silent=True) or {}
    forzar = bool(payload.get("forzar"))
    fecha = (datetime.now(ZoneInfo("America/Lima")) + timedelta(days=dias_adelante)).strftime("%Y-%m-%d")
    datos = _leer_reasignaciones_fresco()
    n = len(datos.get(fecha) or {})
    es_admin = (getattr(g, "perfil", None) or {}).get("rol") == "admin"
    if n and not es_admin:
        # Solo el administrador puede reemplazar una agenda que ya tiene cambios manuales (Valeria, 22/10/2026).
        return jsonify({"ok": False, "solo_admin": True, "fecha": fecha, "cambios": n,
                        "mensaje": f"La agenda del {fecha} ya tiene {n} cambio(s) manual(es). Solo el administrador puede volver a generarla."}), 403
    if n and not forzar:
        return jsonify({"ok": False, "requiere_confirmacion": True, "fecha": fecha, "cambios": n,
                        "mensaje": f"La agenda del {fecha} ya tiene {n} cambio(s) manual(es)."}), 409
    inputs = {"dias_adelante": str(dias_adelante)} if dias_adelante == 0 else None
    if n and forzar:
        inputs = {"dias_adelante": str(dias_adelante), "forzar": "si"}
    ok, mensaje = _disparar_workflow_github(DAILY_WORKFLOW, VERIFICAR_CORTES_REF, inputs)
    if ok and n and forzar:
        perfil = getattr(g, "perfil", None) or {}
        quien = perfil.get("nombre") or perfil.get("usuario") or "desconocido"
        datos.pop(fecha, None)
        log = datos.get("_log") if isinstance(datos.get("_log"), list) else []
        log.append({"ts": datetime.now(ZoneInfo("America/Lima")).isoformat(timespec="seconds"), "fecha": fecha,
                    "origen": "manual", "usuario": quien, "tipo": "regenerada_a_pedido", "ot": "", "cliente": "",
                    "turno": "", "antes": None, "despues": None,
                    "detalle": f"{quien} pidió volver a generar la agenda del {fecha}: se descartaron {n} cambio(s) manual(es)."})
        datos["_log"] = log[-LOG_MAX_EVENTOS:]
        _guardar_reasignaciones_local(datos)
        _commitear_reasignaciones_a_github(datos)
    return jsonify({"ok": ok, "mensaje": mensaje, "fecha": fecha, "descartados": n if forzar else 0}), (200 if ok else 502)


@app.route("/api/actualizar-agenda-hoy", methods=["POST"])
@requiere_accion("agenda_hoy")
def actualizar_agenda_hoy():
    """Botón "Actualizar agenda de hoy" (Valeria, 01/10/2026): proceso diario completo con
    dias_adelante=0 (agenda de HOY). Sirve para recuperar el día cuando la corrida de la tarde
    anterior falló. Tarda ~2-3 minutos y luego Render redeploya con el latest.json nuevo."""
    return _disparar_agenda(0)


@app.route("/api/adelantar-agenda-sharepoint", methods=["POST"])
@requiere_accion("agenda_sharepoint")
def adelantar_agenda_sharepoint():
    fecha = (datetime.now(ZoneInfo("America/Lima")) + timedelta(days=1)).strftime("%Y-%m-%d")
    if _leer_reasignaciones_fresco().get(fecha):
        return jsonify({"ok": False, "mensaje": f"La agenda del {fecha} tiene cambios manuales y está protegida."}), 409
    ok, mensaje = _disparar_workflow_github(
        DAILY_WORKFLOW, VERIFICAR_CORTES_REF, {"dias_adelante": "1", "fuente": "sharepoint"}
    )
    return jsonify({"ok": ok, "mensaje": mensaje}), (200 if ok else 502)


@app.route("/api/actualizar-agenda-manana", methods=["POST"])
@requiere_accion("agenda_ofsc")
def actualizar_agenda_manana():
    """Botón "Adelantar agenda de mañana" (Valeria, 05/10/2026): el proceso diario completo con su
    comportamiento normal (agenda de MAÑANA), sin esperar la corrida automática de la tarde."""
    return _disparar_agenda(1)


@app.route("/api/instalaciones-mes", methods=["POST"])
@requiere_editor
def guardar_instalaciones_mes():
    """Guarda el total de instalaciones de UN mes (Valeria, 02/10/2026) para que
    "Auditorías realizadas / total" se calcule por mes y lo vean todos. Cuerpo:
    {"mes": "YYYY-MM", "valor": 300}. Igual que las reasignaciones: primero en
    disco local y luego se sube al repo para sobrevivir un redeploy."""
    import re as _re

    payload = request.get_json(silent=True) or {}
    mes = str(payload.get("mes", "")).strip()
    try:
        valor = int(payload.get("valor"))
    except (TypeError, ValueError):
        valor = 0
    if not _re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", mes) or not (0 < valor <= 100000):
        return jsonify({"ok": False, "mensaje": "Mes (YYYY-MM) o valor (1 a 100000) inválido."}), 400

    datos: dict = {}
    if INSTALACIONES_MES_RUTA_LOCAL.exists():
        try:
            datos = json.loads(INSTALACIONES_MES_RUTA_LOCAL.read_text(encoding="utf-8"))
        except Exception:
            datos = {}
    datos[mes] = valor
    INSTALACIONES_MES_RUTA_LOCAL.parent.mkdir(parents=True, exist_ok=True)
    INSTALACIONES_MES_RUTA_LOCAL.write_text(
        json.dumps(datos, ensure_ascii=False, indent=2, sort_keys=True), encoding="utf-8"
    )
    ok, mensaje = _commitear_json_a_github(
        INSTALACIONES_MES_RUTA_REPO, datos, f"data: instalaciones de {mes} = {valor} (dashboard)"
    )
    return jsonify({"ok": ok, "mensaje": mensaje})


# ---------- ETs nuevos (Valeria, 03/11/2026) ----------
# Lista editable desde Criterios. Un ET que esta aqui no se asigna a inspectores (motor, backups
# y asignacion manual); los supervisores si pueden tomarlo. El motor la lee de
# dashboard/data/ets_nuevos.json (se sube al repo igual que reasignaciones.json).
# Reserva de 1 semana (Valeria, 03/11/2026): el motor y el dashboard lo liberan solos a los 7 dias
# de 'agregado'; volver a agregarlo renueva la semana.
ETS_NUEVOS_RUTA_REPO = "dashboard_demo/data/ets_nuevos.json"
ETS_NUEVOS_RUTA_LOCAL = DASHBOARD_DIR / "data" / "ets_nuevos.json"


def _leer_ets_nuevos() -> list:
    try:
        datos = json.loads(ETS_NUEVOS_RUTA_LOCAL.read_text(encoding="utf-8"))
        return [e for e in datos.get("ets", []) if isinstance(e, dict) and str(e.get("nombre", "")).strip()]
    except Exception:
        return []


@app.route("/api/ets-nuevos", methods=["POST"])
@requiere_editor
def guardar_ets_nuevos():
    cuerpo = request.get_json(silent=True) or {}
    accion = cuerpo.get("accion")
    nombre = str(cuerpo.get("nombre") or "").strip()
    partner = str(cuerpo.get("partner") or "").strip().upper()
    desde = str(cuerpo.get("desde") or "").strip()[:10]
    hasta = str(cuerpo.get("hasta") or "").strip()[:10]
    if accion not in ("agregar", "editar", "eliminar") or not (3 <= len(nombre) <= 120):
        return jsonify({"ok": False, "mensaje": "Acción o nombre inválido."}), 400
    if accion == "agregar" and partner not in ("BETA", "ALFA"):
        return jsonify({"ok": False, "mensaje": "Selecciona el partner BETA o ALFA."}), 400
    if accion == "editar" or (accion == "agregar" and (desde or hasta)):
        try:
            fecha_desde = datetime.strptime(desde, "%Y-%m-%d").date()
            fecha_hasta = datetime.strptime(hasta, "%Y-%m-%d").date()
        except (TypeError, ValueError):
            return jsonify({"ok": False, "mensaje": "Completa fechas válidas desde y hasta."}), 400
        if fecha_hasta < fecha_desde:
            return jsonify({"ok": False, "mensaje": "La fecha hasta no puede ser anterior a la fecha desde."}), 400

    lista = _leer_ets_nuevos()
    clave = nombre.casefold()
    if accion == "agregar":
        ahora = datetime.now(ZoneInfo("America/Lima")).isoformat(timespec="seconds")
        existente = next((e for e in lista if str(e["nombre"]).strip().casefold() == clave), None)
        if existente:
            # Ya estaba (quizas ya vencido): se actualizan usuario, partner y rango.
            existente["agregado"] = ahora
            existente["por"] = session.get("u") or ""
            existente["partner"] = partner
        else:
            lista.append({"nombre": nombre, "partner": partner, "agregado": ahora, "por": session.get("u") or ""})
        existente = next(e for e in lista if str(e["nombre"]).strip().casefold() == clave)
        if desde and hasta:
            existente["desde"] = desde
            existente["hasta"] = hasta
    elif accion == "editar":
        existente = next((e for e in lista if str(e["nombre"]).strip().casefold() == clave), None)
        if not existente:
            return jsonify({"ok": False, "mensaje": "El ET ya no está en la lista."}), 404
        existente["desde"] = desde
        existente["hasta"] = hasta
        existente["por"] = session.get("u") or existente.get("por", "")
    else:
        lista = [e for e in lista if str(e["nombre"]).strip().casefold() != clave]

    datos = {"ets": lista}
    ETS_NUEVOS_RUTA_LOCAL.parent.mkdir(parents=True, exist_ok=True)
    ETS_NUEVOS_RUTA_LOCAL.write_text(json.dumps(datos, ensure_ascii=False, indent=2), encoding="utf-8")
    verbo = "agregado a" if accion == "agregar" else "actualizado en" if accion == "editar" else "quitado de"
    ok, mensaje = _commitear_json_a_github(
        ETS_NUEVOS_RUTA_REPO, datos, f"data: ET nuevo {verbo} la lista: {nombre} (dashboard) [skip render]"
    )
    return jsonify({"ok": ok, "mensaje": mensaje, "ets": lista})


# ---------- Zonas por inspector (Valeria, 03/11/2026) ----------
# {"zonas": {"Mateo Rojas": ["La Perla", ...]}} en dashboard/data/zonas.json. Las edita el usuario
# editor/admin desde Criterios; el motor las lee del repo. Los demas usuarios solo las ven.
ZONAS_RUTA_REPO = "dashboard_demo/data/zonas.json"
ZONAS_RUTA_LOCAL = DASHBOARD_DIR / "data" / "zonas.json"


@app.route("/api/zonas", methods=["POST"])
@requiere_editor
def guardar_zonas():
    cuerpo = request.get_json(silent=True) or {}
    zonas = cuerpo.get("zonas")
    restricciones = cuerpo.get("restricciones") or {}
    if not isinstance(zonas, dict) or not (1 <= len(zonas) <= 40):
        return jsonify({"ok": False, "mensaje": "Zonas inválidas."}), 400
    if not isinstance(restricciones, dict) or len(restricciones) > 40:
        return jsonify({"ok": False, "mensaje": "Restricciones inválidas."}), 400
    limpio: dict = {}
    for nombre, lista in zonas.items():
        nombre = str(nombre).strip()
        if not (2 <= len(nombre) <= 80) or not isinstance(lista, list) or len(lista) > 30:
            return jsonify({"ok": False, "mensaje": f"Zonas inválidas para {nombre[:40]!r}."}), 400
        vistos, ds = set(), []
        for d in lista:
            d = " ".join(str(d).split())
            if not (2 <= len(d) <= 60):
                return jsonify({"ok": False, "mensaje": "Distrito inválido."}), 400
            if d.casefold() not in vistos:
                vistos.add(d.casefold()); ds.append(d)
        limpio[nombre] = ds
    bloqueos: dict = {}
    for nombre, lista in restricciones.items():
        nombre = str(nombre).strip()
        if not (2 <= len(nombre) <= 80) or not isinstance(lista, list) or len(lista) > 30:
            return jsonify({"ok": False, "mensaje": f"Restricciones inválidas para {nombre[:40]!r}."}), 400
        vistos, ds = set(), []
        for d in lista:
            d = " ".join(str(d).split())
            if not (2 <= len(d) <= 60):
                return jsonify({"ok": False, "mensaje": "Distrito restringido inválido."}), 400
            if d.casefold() not in vistos:
                vistos.add(d.casefold()); ds.append(d)
        bloqueos[nombre] = ds
    datos = {
        "zonas": limpio,
        "restricciones": bloqueos,
        "actualizado": datetime.now(ZoneInfo("America/Lima")).isoformat(timespec="seconds"),
        "por": session.get("u") or "",
    }
    ZONAS_RUTA_LOCAL.parent.mkdir(parents=True, exist_ok=True)
    ZONAS_RUTA_LOCAL.write_text(json.dumps(datos, ensure_ascii=False, indent=2), encoding="utf-8")
    ok, mensaje = _commitear_json_a_github(
        ZONAS_RUTA_REPO, datos, "data: zonas por inspector actualizadas (dashboard) [skip render]"
    )
    return jsonify({"ok": ok, "mensaje": mensaje, "zonas": limpio, "restricciones": bloqueos})


# ---------- Criterios de supervisión ----------
CRITERIOS_SUP_RUTA_REPO = "dashboard_demo/data/criterios_supervision.json"
CRITERIOS_SUP_RUTA_LOCAL = DASHBOARD_DIR / "data" / "criterios_supervision.json"


def _limpiar_et_sup(e: dict, con_motivo: bool = False) -> dict:
    nombre = " ".join(str(e.get("nombre") or "").split())[:120]
    partner = str(e.get("partner") or "").strip().upper()
    if len(nombre) < 3 or partner not in ("BETA", "ALFA"):
        raise ValueError("ET o partner inválido")
    out = {"nombre": nombre, "partner": partner}
    if con_motivo:
        motivo = " ".join(str(e.get("motivo") or "").split())[:240]
        if len(motivo) < 3:
            raise ValueError("El motivo es obligatorio")
        out["motivo"] = motivo
    return out


def _limpiar_et_desempeno(e: dict) -> dict:
    out = _limpiar_et_sup(e)
    desde, hasta = str(e.get("desde") or "")[:10], str(e.get("hasta") or "")[:10]
    try:
        inicio = datetime.strptime(desde, "%Y-%m-%d").date()
        fin = datetime.strptime(hasta, "%Y-%m-%d").date()
    except ValueError as exc:
        raise ValueError("Las fechas de desempeño global bajo no son válidas") from exc
    if fin < inicio:
        raise ValueError("La fecha fin no puede ser anterior a la fecha inicio")
    out.update({"desde": desde, "hasta": hasta})
    return out


@app.route("/api/criterios-supervision", methods=["POST"])
@requiere_editor
def guardar_criterios_supervision():
    cuerpo = request.get_json(silent=True) or {}
    try:
        desempeno = [_limpiar_et_desempeno(e) for e in cuerpo.get("desempeno_bajo", [])][:100]
        criticos = [_limpiar_et_sup(e, True) for e in cuerpo.get("criticos_manuales", [])][:100]
        tmo = [_limpiar_et_sup(e) for e in cuerpo.get("tmo_alto", [])][:100]
        supervisores = {}
        for nombre, cfg in (cuerpo.get("supervisores") or {}).items():
            nombre = " ".join(str(nombre).split())[:80]
            if nombre not in SUPERVISORES_NOMBRES or not isinstance(cfg, dict):
                continue
            partner = str(cfg.get("partner") or "").strip().upper()
            if partner not in ("BETA", "ALFA"):
                raise ValueError(f"Partner inválido para {nombre}")
            zonas, vistos = [], set()
            for zona in cfg.get("zonas", []):
                zona = " ".join(str(zona).split())[:60]
                if len(zona) >= 2 and zona.casefold() not in vistos:
                    vistos.add(zona.casefold()); zonas.append(zona)
            supervisores[nombre] = {"partner": partner, "zonas": zonas[:40]}
    except (TypeError, ValueError) as e:
        return jsonify({"ok": False, "mensaje": str(e)}), 400
    datos = {
        "supervisores": supervisores,
        "desempeno_bajo": desempeno,
        "criticos_manuales": criticos,
        "tmo_alto": tmo,
        "actualizado": datetime.now(ZoneInfo("America/Lima")).isoformat(timespec="seconds"),
        "por": session.get("u") or "",
    }
    CRITERIOS_SUP_RUTA_LOCAL.parent.mkdir(parents=True, exist_ok=True)
    CRITERIOS_SUP_RUTA_LOCAL.write_text(json.dumps(datos, ensure_ascii=False, indent=2), encoding="utf-8")
    ok, mensaje = _commitear_json_a_github(
        CRITERIOS_SUP_RUTA_REPO, datos, "data: criterios de supervision actualizados (dashboard) [skip render]"
    )
    return jsonify({"ok": ok, "mensaje": mensaje, "criterios": datos})


# ---------- Resumen del día (Valeria, 03/11/2026) ----------
# dashboard/data/resumen_dia.json = {"dias": {"YYYY-MM-DD": {prog, auditores, ots   <- lo escribe el motor
#                                                            manual, comentario}}} <- lo escribe esta ruta
RESUMEN_DIA_REPO = "dashboard_demo/data/resumen_dia.json"
RESUMEN_DIA_LOCAL = DASHBOARD_DIR / "data" / "resumen_dia.json"
_CLAVES_MANUAL = ("prog", "fin", "fall", "nocul", "repro", "canc")


def _leer_resumen_dia() -> dict:
    """Lee la versión más fresca (GitHub) y si no se puede, la copia local."""
    if GITHUB_TOKEN:
        try:
            r = requests.get(
                f"https://api.github.com/repos/{GITHUB_REPO}/contents/{RESUMEN_DIA_REPO}",
                headers={"Authorization": f"Bearer {GITHUB_TOKEN}", "Accept": "application/vnd.github.raw+json"},
                timeout=15)
            if r.status_code == 200:
                return json.loads(r.text)
        except Exception:
            pass
    try:
        return json.loads(RESUMEN_DIA_LOCAL.read_text(encoding="utf-8"))
    except Exception:
        return {}


@app.route("/api/resumen-dia", methods=["POST"])
@requiere_editor
def guardar_resumen_dia():
    """Cuerpo: {fecha, comentario?, manual?: {AM|PM: {prog,fin,fall,nocul}}}.
    El comentario se puede dejar en cualquier fecha; las cifras manuales solo en el día en curso."""
    c = request.get_json(silent=True) or {}
    fecha = str(c.get("fecha") or "")
    try:
        datetime.strptime(fecha, "%Y-%m-%d")
    except ValueError:
        return jsonify({"ok": False, "mensaje": "Fecha inválida."}), 400
    hoy = datetime.now(ZoneInfo("America/Lima")).strftime("%Y-%m-%d")
    datos = _leer_resumen_dia()
    dia = datos.setdefault("dias", {}).setdefault(fecha, {})
    if "comentario" in c:
        txt = str(c.get("comentario") or "").strip()[:1000]
        dia["comentario"] = txt
        dia["comentario_por"] = session.get("u") or ""
    if "turnos" in c:
        # la base no trae la ventana de la orden (AM/PM): se marca a mano, en cualquier fecha
        tur = dia.setdefault("turnos", {})
        for ot, t in (c.get("turnos") or {}).items():
            ot = str(ot).strip()
            if not re.fullmatch(r"\d{3,20}", ot):
                continue
            if t in ("AM", "PM"):
                tur[ot] = t
            else:
                tur.pop(ot, None)
    if "inspectores" in c:
        # lo que Valeria reparte por inspector y turno (AM/PM): manda sobre la base, en cualquier fecha
        if c["inspectores"] is None:
            dia.pop("inspectores", None)
            dia.pop("inspectores_base", None)
        else:
            lim = {}
            for nom, turnos in (c["inspectores"] or {}).items():
                nom = " ".join(str(nom).split())
                if not (2 <= len(nom) <= 60) or not isinstance(turnos, dict) or len(lim) >= 30:
                    return jsonify({"ok": False, "mensaje": "Inspector inválido."}), 400
                lim[nom] = {}
                for t in ("AM", "PM"):
                    v = turnos.get(t) or {}
                    try:
                        lim[nom][t] = {k: int(v.get(k) or 0) for k in ("prog", "fin", "nocul", "fall", "repro", "canc")}
                    except (TypeError, ValueError):
                        return jsonify({"ok": False, "mensaje": "Cantidad inválida."}), 400
                    if any(not (0 <= x <= 999) for x in lim[nom][t].values()):
                        return jsonify({"ok": False, "mensaje": "Cantidad fuera de rango (0-999)."}), 400
            dia["inspectores"] = lim
            base_lim = {}
            for nom, turnos in (c.get("inspectores_base") or {}).items():
                nom = " ".join(str(nom).split())
                if nom not in lim or not isinstance(turnos, dict):
                    continue
                base_lim[nom] = {}
                for t in ("AM", "PM"):
                    v = turnos.get(t) or {}
                    try:
                        base_lim[nom][t] = {k: max(0, min(999, int(v.get(k) or 0))) for k in ("prog", "fin", "nocul", "fall", "repro", "canc")}
                    except (TypeError, ValueError):
                        return jsonify({"ok": False, "mensaje": "Base de comparación inválida."}), 400
            dia["inspectores_base"] = base_lim
        dia["inspectores_por"] = session.get("u") or ""
    if "manual" in c:
        if fecha != hoy:
            return jsonify({"ok": False, "mensaje": "Las cifras solo se editan el mismo día; los días pasados salen de la base."}), 400
        man = {}
        for t in ("AM", "PM"):
            v = (c["manual"] or {}).get(t) or {}
            man[t] = {k: int(v[k]) for k in _CLAVES_MANUAL if k in v and v[k] is not None and 0 <= int(v[k]) <= 999}
        dia["manual"] = man
    datos["actualizado"] = datetime.now(ZoneInfo("America/Lima")).isoformat(timespec="seconds")
    RESUMEN_DIA_LOCAL.parent.mkdir(parents=True, exist_ok=True)
    RESUMEN_DIA_LOCAL.write_text(json.dumps(datos, ensure_ascii=False, indent=1), encoding="utf-8")
    ok, mensaje = _commitear_json_a_github(RESUMEN_DIA_REPO, datos, "data: resumen del día actualizado (dashboard) [skip render]")
    return jsonify({"ok": ok, "mensaje": mensaje, "dia": dia})


# ---------- registro de cambios (Valeria, 20/10/2026) ----------
# Cada cambio manual queda anotado dentro de reasignaciones.json, en la clave "_log" (una sola
# escritura / un solo commit por cambio). Las corridas automaticas anotan lo suyo en
# dashboard/data/log_motor.json (lo escribe solo GitHub Actions, ver scripts/proteger_asignacion.py).
LOG_MOTOR_RUTA_LOCAL = DASHBOARD_DIR / "data" / "log_motor.json"
LOG_MAX_EVENTOS = 3000


def _info_latest(fecha: str) -> dict:
    try:
        latest = json.loads((DASHBOARD_DIR / "data" / "latest.json").read_text(encoding="utf-8"))
    except Exception:
        return {}
    if latest.get("fecha") != fecha:
        return {}
    return {str(a.get("ot", "")).strip(): a for a in latest.get("actividades", []) if a.get("ot")}


def _anotar_cambios_en_log(datos: dict, fecha: str, previo: dict, cambios: dict) -> None:
    """Agrega a datos["_log"] una linea por cada OT cuyo auditor realmente cambio."""
    info = _info_latest(fecha)
    ahora = datetime.now(ZoneInfo("America/Lima")).isoformat(timespec="seconds")
    perfil = getattr(g, "perfil", None) or {}
    quien = perfil.get("nombre") or perfil.get("usuario") or "desconocido"
    nuevos = []
    for ot, despues in cambios.items():
        ot = str(ot)
        antes = previo[ot] if ot in previo else ((info.get(ot) or {}).get("auditor") or None)
        if (antes or None) == (despues or None):
            continue
        act = info.get(ot) or {}
        nuevos.append({"ts": ahora, "fecha": fecha, "origen": "manual", "usuario": quien,
                       "tipo": "reasignada", "ot": ot, "cliente": act.get("nombre", ""),
                       "turno": act.get("turno", ""), "antes": antes or None, "despues": despues or None,
                       "detalle": ""})
    if nuevos:
        log = datos.get("_log")
        log = log if isinstance(log, list) else []
        datos["_log"] = (log + nuevos)[-LOG_MAX_EVENTOS:]


@app.route("/api/log-asignaciones", methods=["GET"])
@requiere_login
def obtener_log_asignaciones():
    """Registro de cambios de una fecha (?fecha=YYYY-MM-DD): los manuales (reasignaciones.json)
    y los del proceso automatico (log_motor.json), del mas nuevo al mas viejo."""
    fecha = request.args.get("fecha", "")
    eventos = []
    datos = _leer_reasignaciones_local()
    if isinstance(datos.get("_log"), list):
        eventos += [e for e in datos["_log"] if e.get("fecha") == fecha]
    try:
        motor = json.loads(LOG_MOTOR_RUTA_LOCAL.read_text(encoding="utf-8"))
        eventos += [e for e in motor.get("eventos", []) if e.get("fecha") == fecha]
    except Exception:
        pass
    eventos.sort(key=lambda e: str(e.get("ts", "")), reverse=True)
    return jsonify({"fecha": fecha, "eventos": eventos})


@app.route("/api/reasignaciones", methods=["GET"])
@requiere_login
def obtener_reasignaciones():
    """Devuelve las reasignaciones guardadas para una fecha (?fecha=YYYY-MM-DD).
    Lee del disco local -- ya viene actualizado con lo último que se guardó
    (ver POST abajo) sin necesidad de llamar a GitHub en cada carga de
    página."""
    fecha = request.args.get("fecha", "")
    datos = _leer_reasignaciones_fresco(max_edad=20)
    return jsonify({"fecha": fecha, "overrides": datos.get(fecha, {})})


def _auditor_base(fecha: str, ot: str, previo: dict):
    """Quién tiene hoy la OT según el servidor: lo ya guardado, o si no, lo que
    puso el motor en latest.json (solo si esa agenda es de la misma fecha).
    Devuelve (conocido, auditor)."""
    if ot in previo:
        return True, previo[ot]
    try:
        latest = json.loads((DASHBOARD_DIR / "data" / "latest.json").read_text(encoding="utf-8"))
        if latest.get("fecha") == fecha:
            for act in latest.get("actividades", []):
                if str(act.get("ot", "")).strip() == ot:
                    return True, act.get("auditor") or None
            return True, None
    except Exception:
        pass
    return False, None


def _conflicto_turno(fecha: str, estado: dict, cambios: dict):
    """Regla: máximo 2 actividades por persona en cada turno (AM/PM). Inspectores:
    2 en AM desde el 02/11/2026 y 2 en PM desde el 09/11/2026 (Valeria: "que me
    permita asignar 2 actividades PM a un inspector"); supervisores: 2 por turno.
    Si el cambio deja a alguien con mas de las permitidas en el mismo turno
    (porque otra persona ya le asigno una y esta pantalla estaba vieja),
    devuelve el mensaje de error."""
    try:
        latest = json.loads((DASHBOARD_DIR / "data" / "latest.json").read_text(encoding="utf-8"))
    except Exception:
        return None
    if latest.get("fecha") != fecha:
        return None
    info = {}
    for act in latest.get("actividades", []):
        ot = str(act.get("ot", "")).strip()
        if ot:
            info[ot] = (act.get("turno"), act.get("auditor") or None)
    por_turno: dict = {}
    for ot, (turno, base) in info.items():
        auditor = estado[ot] if ot in estado else base
        if auditor:
            por_turno.setdefault((auditor, turno), []).append(ot)
    for ot, nuevo in cambios.items():
        if not nuevo or str(ot) not in info:
            continue
        turno = info[str(ot)][0]
        if _leer_bloques_agenda().get(fecha, {}).get(nuevo, {}).get(turno):
            return f"{nuevo} tiene una actividad interna en {turno}. Retírala antes de asignar una OT."
        otras = [x for x in por_turno.get((nuevo, turno), []) if x != str(ot)]
        # Valeria, 09/11/2026: 2 por turno para todos. Supervisores: 2 por turno; inspectores:
        # 2 en AM (02/11/2026) y ahora tambien 2 en PM (antes el tope PM era 1 y el servidor
        # rechazaba la 2.a actividad PM aunque la pantalla la permitia).
        tope = 2
        if len(otras) >= tope:
            return (f"{nuevo} ya tiene {tope} actividad(es) asignada(s) en el turno {turno} "
                    f"(OT {', '.join(otras)}). Otra persona la asignó hace un momento; se actualizó tu pantalla.")
    return None


def _leer_bloques_agenda() -> dict:
    try:
        local = json.loads(BLOQUES_RUTA_LOCAL.read_text(encoding="utf-8"))
        if not isinstance(local, dict):
            local = {}
    except (OSError, ValueError):
        local = {}
    if not GITHUB_TOKEN:
        return local
    try:
        url = f"https://api.github.com/repos/{GITHUB_REPO}/contents/{BLOQUES_RUTA_REPO}?ref={VERIFICAR_CORTES_REF}"
        resp = requests.get(url, headers={"Authorization": f"Bearer {GITHUB_TOKEN}",
                                          "Accept": "application/vnd.github+json"}, timeout=10)
        if resp.status_code == 200:
            remoto = json.loads(base64.b64decode(resp.json()["content"]).decode("utf-8"))
            if isinstance(remoto, dict):
                if remoto != local:
                    BLOQUES_RUTA_LOCAL.parent.mkdir(parents=True, exist_ok=True)
                    BLOQUES_RUTA_LOCAL.write_text(json.dumps(remoto, ensure_ascii=False, indent=2), encoding="utf-8")
                return remoto
    except (requests.RequestException, ValueError, KeyError, OSError):
        pass
    return local


@app.route("/api/bloques-agenda", methods=["GET", "POST"])
@requiere_login
def bloques_agenda():
    if request.method == "GET":
        fecha = str(request.args.get("fecha", ""))
        if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", fecha):
            return jsonify({"ok": False, "mensaje": "Fecha inválida."}), 400
        return jsonify({"ok": True, "fecha": fecha, "bloques": _leer_bloques_agenda().get(fecha, {})})

    if g.perfil["rol"] not in ("admin", "editor"):
        return jsonify({"ok": False, "mensaje": "Tu usuario no puede editar la agenda."}), 403
    payload = request.get_json(silent=True) or {}
    fecha = str(payload.get("fecha", ""))
    auditor = str(payload.get("auditor", "")).strip()
    turno = str(payload.get("turno", ""))
    tipo = payload.get("tipo")
    motivo = str(payload.get("motivo", "")).strip()
    inicio = str(payload.get("inicio", ""))
    fin = str(payload.get("fin", ""))
    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", fecha) or not auditor or len(auditor) > 100 or turno not in ("AM", "PM"):
        return jsonify({"ok": False, "mensaje": "Fecha, persona o turno inválido."}), 400
    alcance = g.perfil.get("alcance")
    if g.perfil["rol"] != "admin" and ((alcance == "inspectores" and auditor in SUPERVISORES_NOMBRES) or
                                      (alcance == "supervisores" and auditor not in SUPERVISORES_NOMBRES)):
        return jsonify({"ok": False, "mensaje": "Tu usuario no puede editar este tipo de agenda."}), 403
    tipos = {"Reunión en oficina", "Capacitación", "Asuntos camioneta", "Descanso médico", "Vacaciones", "Orden B2B", "Otros"}
    if tipo is not None and (not isinstance(tipo, str) or tipo not in tipos or len(motivo) > 160 or (tipo == "Otros" and not motivo)):
        return jsonify({"ok": False, "mensaje": "Tipo o motivo de actividad inválido."}), 400
    if tipo is not None:
        limites = {"AM": ("09:00", "13:00"), "PM": ("13:00", "18:00")}[turno]
        if (not re.fullmatch(r"\d{2}:\d{2}", inicio) or not re.fullmatch(r"\d{2}:\d{2}", fin)
                or not (limites[0] <= inicio < fin <= limites[1])
                or int(inicio[3:]) >= 60 or int(fin[3:]) >= 60):
            return jsonify({"ok": False, "mensaje": f"El horario debe estar entre {limites[0]} y {limites[1]} y tener una duración válida."}), 400
    b2b = {}
    if tipo == "Orden B2B":
        if auditor in SUPERVISORES_NOMBRES:
            return jsonify({"ok": False, "mensaje": "Esta OT B2B manual se registra en un inspector."}), 403
        ot = str(payload.get("ot", "")).strip().upper()
        cliente = str(payload.get("cliente", "")).strip()
        especialista = str(payload.get("especialista", "")).strip()
        distrito = str(payload.get("distrito", "")).strip()
        if (not re.fullmatch(r"[A-Z0-9-]{3,30}", ot) or not cliente or not especialista
                or max(map(len, (cliente, especialista, distrito))) > 160):
            return jsonify({"ok": False, "mensaje": "Completa OT, cliente y ET de B2B (máximo 160 caracteres)."}), 400
        def norm_et(texto):
            texto = unicodedata.normalize("NFKD", texto).encode("ascii", "ignore").decode().upper()
            return re.sub(r"\s+", " ", re.sub(r"^(ALFA|BETA)[_ ]+", "", texto)).strip().split()
        et = norm_et(especialista)
        for nuevo in _leer_ets_nuevos():
            otro = norm_et(str(nuevo.get("nombre", "")))
            if not (len(et) > 1 and len(otro) > 1 and et[0] == otro[0] and set(et[1:]) & set(otro[1:])):
                continue
            desde = str(nuevo.get("desde", ""))[:10]
            hasta = str(nuevo.get("hasta", ""))[:10]
            if not hasta:
                try:
                    hasta = (datetime.fromisoformat(str(nuevo.get("agregado", ""))[:10]) + timedelta(days=6)).date().isoformat()
                except ValueError:
                    hasta = "9999-12-31"
            if (not desde or fecha >= desde) and fecha <= hasta:
                return jsonify({"ok": False, "mensaje": "Un ET nuevo o reservado no puede asignarse a un inspector."}), 409
        b2b = {"ot": ot, "cliente": cliente, "especialista": especialista, "distrito": distrito,
               "detalle": motivo}
        motivo = " · ".join(x for x in (cliente, especialista, distrito, motivo) if x)
    try:
        latest = json.loads((DASHBOARD_DIR / "data" / "latest.json").read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return jsonify({"ok": False, "mensaje": "No se pudo verificar la agenda actual."}), 503
    if latest.get("fecha") != fecha:
        return jsonify({"ok": False, "mensaje": "La agenda cambió de fecha. Recarga la página."}), 409
    if b2b:
        if any(str(a.get("ot", "")).strip().upper() == b2b["ot"] for a in latest.get("actividades", [])):
            return jsonify({"ok": False, "mensaje": "Esta OT ya existe en la agenda OFSC."}), 409
        otros = _leer_bloques_agenda().get(fecha, {})
        if any(b.get("ot") == b2b["ot"] for nombre, turnos in otros.items() for t, b in turnos.items()
               if nombre != auditor or t != turno):
            return jsonify({"ok": False, "mensaje": "Esta OT B2B ya está registrada en otra casilla."}), 409
    if tipo is not None:
        overrides = _leer_reasignaciones_fresco().get(fecha, {})
        ocupadas = [a for a in latest.get("actividades", []) if a.get("turno") == turno and
                    (((overrides.get(str(a.get("ot", "")), a.get("auditor")) or None) == auditor)
                     or a.get("supervisor_apoyo") == auditor)]
        if len(ocupadas) >= 2:
            return jsonify({"ok": False, "mensaje": f"{auditor} ya tiene dos OT en {turno}. Libera una antes de agregar actividad."}), 409
        if ocupadas:
            def minutos(s):
                return int(s[:2]) * 60 + int(s[3:])
            libre = max(minutos(inicio) - minutos(limites[0]), minutos(limites[1]) - minutos(fin))
            if libre < 30:
                return jsonify({"ok": False, "mensaje": "Deja al menos 30 minutos libres para la OT existente."}), 409
    datos = _leer_bloques_agenda()
    anterior = json.dumps(datos, ensure_ascii=False, indent=2)
    dia = datos.setdefault(fecha, {})
    turnos = dia.setdefault(auditor, {})
    if tipo is None:
        turnos.pop(turno, None)
        if not turnos:
            dia.pop(auditor, None)
        if not dia:
            datos.pop(fecha, None)
    else:
        turnos[turno] = {"tipo": tipo, "motivo": motivo, "inicio": inicio, "fin": fin, **b2b}
    BLOQUES_RUTA_LOCAL.parent.mkdir(parents=True, exist_ok=True)
    BLOQUES_RUTA_LOCAL.write_text(json.dumps(datos, ensure_ascii=False, indent=2), encoding="utf-8")
    ok, mensaje = _commitear_json_a_github(BLOQUES_RUTA_REPO, datos, "data: actualizar bloques de agenda [skip render]")
    if not ok:
        BLOQUES_RUTA_LOCAL.write_text(anterior, encoding="utf-8")
        return jsonify({"ok": False, "mensaje": "No se pudo guardar el bloque para todos: " + mensaje}), 503
    return jsonify({"ok": ok, "mensaje": mensaje, "bloques": datos.get(fecha, {})})


def _guardar_cambios_reasignacion(fecha: str, cambios: dict):
    """Mezcla SOLO las OT que la persona cambió con lo ya guardado (no pisa lo
    de otros usuarios ni congela el resto de la agenda). Valida el alcance."""
    datos = _leer_reasignaciones_fresco()
    previo = datos.get(fecha, {})
    alcance = g.perfil.get("alcance")
    es_admin = g.perfil["rol"] == "admin"
    for ot, nuevo in cambios.items():
        if nuevo is not None and not isinstance(nuevo, str):
            return jsonify({"ok": False, "mensaje": "Cambio inválido."}), 400
        if es_admin or alcance not in ("supervisores", "inspectores"):
            continue
        conocido, antes = _auditor_base(fecha, str(ot), previo)
        if alcance == "supervisores":
            ok_nuevo = nuevo is None or nuevo in SUPERVISORES_NOMBRES
            ok_antes = (not conocido) or antes is None or antes in SUPERVISORES_NOMBRES
            if not (ok_nuevo and ok_antes):
                return jsonify({"ok": False, "mensaje": "Tu usuario solo puede asignar a supervisores."}), 403
        else:
            if nuevo in SUPERVISORES_NOMBRES or (conocido and antes in SUPERVISORES_NOMBRES):
                return jsonify({"ok": False, "mensaje": "Tu usuario no puede asignar a supervisores."}), 403
    nuevo_dia = dict(previo)
    for ot, nuevo in cambios.items():
        nuevo_dia[str(ot)] = nuevo
    conflicto = _conflicto_turno(fecha, nuevo_dia, cambios)
    if conflicto:
        return jsonify({"ok": False, "mensaje": conflicto}), 409
    datos[fecha] = nuevo_dia
    _anotar_cambios_en_log(datos, fecha, previo, cambios)
    _guardar_reasignaciones_local(datos)
    ok, mensaje = _commitear_reasignaciones_a_github(datos)
    _FRESCO.update(t=time.time(), datos=datos)
    return jsonify({"ok": ok, "mensaje": mensaje})


@app.route("/api/reasignaciones", methods=["POST"])
@requiere_editor
def guardar_reasignaciones():
    """Guarda las reasignaciones de una fecha para TODOS: primero en disco
    local (consistencia inmediata en esta instancia) y después las sube a
    GitHub (para que sobrevivan un redeploy). Cuerpo esperado:
    {"fecha": "YYYY-MM-DD", "overrides": {ot: auditor|null, ...}}."""
    payload = request.get_json(silent=True) or {}
    fecha = str(payload.get("fecha", "")).strip()
    cambios = payload.get("cambios")
    if fecha and isinstance(cambios, dict):
        return _guardar_cambios_reasignacion(fecha, cambios)
    if isinstance(payload.get("overrides"), dict):
        # Página vieja (guardaba una foto de TODA la agenda y podía pisar lo de
        # otros usuarios). Ya no se acepta: hay que recargar con Ctrl+F5.
        return jsonify({"ok": False, "mensaje": "Tu página está desactualizada. Recárgala con Ctrl+F5 y vuelve a intentar el cambio."}), 409
    overrides = payload.get("overrides")
    if not fecha or not isinstance(overrides, dict):
        return jsonify({"ok": False, "mensaje": "Falta 'fecha' o 'overrides' (objeto) en el cuerpo."}), 400

    datos = _leer_reasignaciones_fresco()
    alcance = g.perfil.get("alcance")
    if alcance == "inspectores" and g.perfil["rol"] != "admin":
        # Usuario de Auditoria: no puede tocar actividades de supervisores.
        previo = datos.get(fecha, {})
        for ot, nuevo in overrides.items():
            if ot not in previo:
                if nuevo in SUPERVISORES_NOMBRES:
                    return jsonify({"ok": False, "mensaje": "Tu usuario no puede asignar a supervisores."}), 403
                continue
            antes = previo[ot]
            if nuevo != antes and (nuevo in SUPERVISORES_NOMBRES or antes in SUPERVISORES_NOMBRES):
                return jsonify({"ok": False, "mensaje": "Tu usuario no puede asignar a supervisores."}), 403
    if alcance == "supervisores" and g.perfil["rol"] != "admin":
        # Usuario de Supervision: solo puede tocar actividades de supervisores
        # (asignar a un supervisor, o cambiar/quitar a quien ya era supervisor).
        previo = datos.get(fecha, {})
        for ot, nuevo in overrides.items():
            if ot not in previo:
                continue
            antes = previo[ot]
            if nuevo == antes:
                continue
            if nuevo in SUPERVISORES_NOMBRES or antes in SUPERVISORES_NOMBRES:
                continue
            return jsonify({"ok": False, "mensaje": "Tu usuario solo puede asignar a supervisores."}), 403
    previo_dia = datos.get(fecha, {})
    datos[fecha] = overrides
    _anotar_cambios_en_log(datos, fecha, previo_dia, {k: v for k, v in overrides.items() if previo_dia.get(k) != v})
    _guardar_reasignaciones_local(datos)

    ok, mensaje = _commitear_reasignaciones_a_github(datos)
    return jsonify({"ok": ok, "mensaje": mensaje})


@app.after_request
def _sin_cache_html(resp):
    """El navegador siempre revalida las páginas HTML: así nadie se queda con
    una versión vieja del dashboard después de un deploy."""
    if (resp.mimetype or "") == "text/html":
        resp.headers["Cache-Control"] = "no-cache, must-revalidate"
    return resp


@app.route("/")
@requiere_login
def index():
    return send_from_directory(DASHBOARD_DIR, "index.html")


@app.route("/<path:ruta>")
@requiere_login
def estatico(ruta):
    return send_from_directory(DASHBOARD_DIR, ruta)


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "8000"))
    app.run(host="0.0.0.0", port=port)
