#!/usr/bin/env python3
"""
download_ofsc.py
-----------------
Inicia sesión en la consola de despacho de Oracle Field Service Cloud
(ejemplo.fs.ocs.oraclecloud.com) con las credenciales de Valeria y
descarga el export de actividades del día como .xlsx.

*** ESTADO (02/09/2026): la captura de depuración (ver más abajo) mostró
    la causa real del primer timeout: "Se ha superado el número máximo de
    sesiones" -- OFSC no deja entrar si ya hay sesiones abiertas del mismo
    usuario y pide marcar una casilla para cerrar la más antigua. Valeria
    confirma que hay 3 casuísticas después de mandar el formulario de
    login: (1) entra derecho, (2) "máximo de sesiones" -- aparece la
    casilla "delsession" para cerrar la sesión más antigua, (3) timeout de
    sesión -- solo pide reingresar la contraseña (sin casilla). En los
    casos 2 y 3 el campo de contraseña queda vacío y hay que reintentar el
    login. Se agregó _completar_login() para manejar los 3 casos. ***

*** ESTADO (03/09/2026): el error real de una corrida en GitHub Actions
    mostró que el botón "Iniciar" se quedaba deshabilitado para siempre
    (timeout de 60s, "element is not enabled") aunque .fill() del campo de
    contraseña no tiró ningún error -- y en la captura de depuración el
    campo salía vacío. Es un problema conocido de los formularios Oracle
    JET (como el de OFSC): sus componentes no siempre "ven" el valor
    puesto por .fill() (no dispara eventos de teclado reales) y terminan
    revirtiendo el campo, por eso el botón nunca se habilitaba. Se
    reemplazó .fill() por escritura tecla por tecla (ver _llenar_campo),
    que sí dispara los eventos reales que el formulario necesita. Con
    esto, login + día siguiente + Acciones + Exportar + descarga ya
    corrieron bien de punta a punta en una corrida real. ***

*** ESTADO (03/09/2026, 2da corrida): el export completo bajó bien pero le
    faltaba la columna "Recurso" (el técnico asignado ese día) -- Valeria
    comparó su export manual contra el del robot y esa fue la única
    diferencia entre los dos. Confirmó que basta con que el panel "Ver" del
    toolbar tenga "Filtros: *" y la casilla "Aplicar jerárquicamente"
    marcada para que "Recurso" salga bien. Se agregó _asegurar_filtro_ver()
    para dejar eso así antes de exportar. ***

*** ESTADO (03/09/2026, 3ra corrida): con el fix de arriba, "Recurso" ya
    salió completo, pero el export completo vino con actividades de OTRAS
    carteras mezcladas (BAFI, Field Ops, GPON, PROY_ESPECIALES -- todas
    hermanas de CALIDAD_CAMPO bajo "DOTecnicas") -- sin ningún técnico
    "ALFA_" (formato normal de CALIDAD_CAMPO). El filtro "jerárquico" cascadea
    desde lo que esté seleccionado en el panel izquierdo (árbol de
    carteras) en ese momento -- si el robot no queda parado en
    "CALIDAD_CAMPO" mismo, trae todo lo de abajo del nodo donde sí esté
    parado. Se agregó _seleccionar_bucket_calidad_campo() para hacer clic ahí
    explícitamente antes de tocar el filtro "Ver" o exportar. ***

*** ESTADO (10/09/2026): Valeria pidió 2 cortes adicionales durante el
    propio día de auditoría (8:30am y 12pm hora de Lima) para revisar si
    alguna actividad ya asignada/reasignada se canceló o suspendió después
    de armada la agenda, y reasignarla sola si es así (ver
    scraper/verificar_cortes.py). Para eso, `_ir_a_manana()` se generalizó a
    `_ir_a_dia(page, dias_adelante)` -- con dias_adelante=0 se queda en el
    día de HOY (no navega el calendario para nada), en vez de ir siempre a
    mañana. El uso de siempre (run_daily.py, la tarde anterior) sigue igual,
    con dias_adelante=1 por defecto. ***

*** ESTADO (03/09/2026, 4ta corrida): _seleccionar_bucket_calidad_campo()
    tiró timeout esperando ver "CALIDAD_CAMPO" -- la captura de depuración
    mostró que el árbol carga colapsado (queda parado en la raíz, el
    nodo raíz) y solo se ven las carpetas de primer nivel (DOT-Inteligencia
    Operacional / DOTecnicas / Servicios), sin hijos cargados
    todavía (el HTML trae <div class="edt-children toa-hidden"></div>
    vacío). Había que hacer clic primero en la flechita "Ampliar" de
    "DOTecnicas" para que cargue sus hijos (BAFI, Field Ops, GPON,
    CALIDAD_CAMPO, PROY_ESPECIALES) -- recién ahí aparece "CALIDAD_CAMPO" para
    poder hacer clic. Se agregó ese paso. Pendiente de confirmar en una
    corrida real. ***

  1. Login: maneja reintento automático (ver _completar_login) para los 3
     casos de arriba. Pendiente de confirmar en una corrida real de
     GitHub Actions.
  2. Día siguiente: usa el mismo botón de fecha del toolbar (ej. "01 Sep")
     para abrir el calendario y elegir el día de mañana (hora de Lima).
  3. Exportar: el botón "Acciones" -> "Exportar" usa los selectores
     reales tomados de la consola de despacho (captura + HTML que
     mandó Valeria el 01/09/2026).
  4. Si el login pide un segundo factor (MFA/OTP), este enfoque no sirve
     tal cual -- hay que resolverlo con TI (token de aplicación, IP
     exceptuada, o usar la API REST si logran habilitarla).

Variables de entorno esperadas (ver .env.example):
    OFSC_URL, OFSC_USERNAME, OFSC_PASSWORD

Uso:
    python scraper/download_ofsc.py --salida data/output/export_completo_hoy.xlsx
"""
from __future__ import annotations

import argparse
import os
from datetime import datetime, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

from dotenv import load_dotenv
from playwright.sync_api import Page, sync_playwright

load_dotenv()

LIMA_TZ = ZoneInfo("America/Lima")


def _ir_a_dia(page: Page, dias_adelante: int = 1) -> None:
    """Avanza la consola de despacho a "hoy + dias_adelante" días.

    Antes esta función (`_ir_a_manana`) solo sabía ir al día siguiente --
    era suficiente porque el único uso era `run_daily.py` armando la agenda
    de mañana la tarde anterior. Generalizada (10/09/2026) porque
    `scraper/verificar_cortes.py` necesita quedarse en el día de HOY
    (dias_adelante=0) para los cortes de media mañana/mediodía que revisan
    si alguna actividad ya asignada se canceló/suspendió -- no tiene
    sentido navegar a mañana para eso.

    Si dias_adelante es 0, no toca el calendario para nada -- la consola de
    despacho ya abre parada en el día de hoy por defecto, no hace falta
    ningún clic.

    Confirmado con captura + HTML real (01/09/2026): no hay una flecha
    separada de "día siguiente" -- lo que Valeria llama "la flecha" es
    el botón que muestra la fecha actual en el toolbar (ej. "01 Sep").
    Al hacer clic se abre un calendario para elegir el día.

    OJO (corregido 03/09/2026 con captura + HTML reales de una corrida en
    GitHub Actions): el calendario que se abre NO es el "#ui-datepicker-div"
    genérico -- ese id existe en el HTML de la página pero nunca se usa,
    siempre queda oculto (por eso el intento anterior se quedaba esperando
    para siempre). El calendario real vive dentro de ".calendar-container"
    y muestra DOS meses uno al lado del otro (el actual + el siguiente),
    así que normalmente "mañana" ya es visible sin tocar "Siguiente" --
    igual se deja un intento con la flecha por si acaso solo se ve un mes.
    Cada celda de día trae data-day/data-month/data-year (mes 0-indexado,
    ej. septiembre = 8), así que el clic es por esos atributos y no por el
    texto visible -- no hay ambigüedad entre "2"/"12"/"20" ni depende del
    idioma del nombre del mes.

    Usamos la fecha de Lima (no la del servidor de GitHub Actions, que
    corre en UTC) para calcular el día objetivo, igual que CUTOFF_HOUR_LIMA
    en el resto del proyecto.
    """
    if dias_adelante == 0:
        return

    hoy_lima = datetime.now(LIMA_TZ).date()
    objetivo = hoy_lima + timedelta(days=dias_adelante)

    # Abre el calendario (botón que muestra la fecha actual, ej. "01 Sep").
    page.locator('[data-ofsc-id="toolbar-date-button-value"]').first.click()
    page.locator(".calendar-container .ui-datepicker-calendar").first.wait_for(state="visible")

    celda_objetivo = page.locator(
        f'.calendar-container td[data-day="{objetivo.day}"]'
        f'[data-month="{objetivo.month - 1}"][data-year="{objetivo.year}"] a'
    ).first

    # Por si el calendario solo muestra un mes en algún estado -- avanza
    # con "Siguiente" y recién ahí busca la celda.
    if celda_objetivo.count() == 0:
        page.locator(".calendar-container .ui-datepicker-next").click()

    celda_objetivo.click()


def _seleccionar_bucket_calidad_campo(page: Page) -> None:
    """Hace clic en "CALIDAD_CAMPO" en el árbol de carteras del panel
    izquierdo de la consola de despacho.

    Confirmado por Valeria (03/09/2026): el export automático (ya con el
    filtro "Ver" en Filtros=* + jerárquico, ver _asegurar_filtro_ver) salió
    con actividades de OTRAS carteras mezcladas -- BAFI, Field Ops, GPON,
    PROY_ESPECIALES, todas hermanas de CALIDAD_CAMPO bajo "DOTecnicas" en el
    árbol -- y ningún técnico con el prefijo "ALFA_" (el formato normal de
    CALIDAD_CAMPO). El filtro "jerárquico" cascadea hacia abajo desde lo que
    esté seleccionado en ESE momento en el panel izquierdo: si el robot
    queda parado en un nodo más arriba (ej. "DOTecnicas", el padre) en vez
    de "CALIDAD_CAMPO" directamente, trae todo lo de abajo también. Por eso,
    antes de tocar el filtro "Ver" o exportar, hacemos clic en
    "CALIDAD_CAMPO" explícitamente en vez de asumir que ya viene
    seleccionado por defecto al loguearse.

    Confirmado con captura real (03/09/2026, 4ta corrida): el árbol carga
    colapsado -- queda parado en la raíz y solo se ven las
    carpetas de primer nivel (DOT-Inteligencia Operacional / DOTecnicas /
    Servicios), sin hijos cargados todavía. Hay que hacer clic
    primero en la flechita "Ampliar" de "DOTecnicas" para que cargue sus
    hijos -- recién ahí aparece "CALIDAD_CAMPO" en el DOM.
    """
    calidad = page.locator("span.rtl-prov-name", has_text="CALIDAD_CAMPO").first
    if calidad.count() == 0 or not calidad.is_visible():
        fila_dotecnicas = page.locator(
            ".edt-row", has=page.locator("span.rtl-prov-name", has_text="DOTecnicas")
        ).first
        fila_dotecnicas.locator(".edt-open").first.click()
        calidad = page.locator("span.rtl-prov-name", has_text="CALIDAD_CAMPO").first

    calidad.wait_for(state="visible", timeout=30_000)
    calidad.click()


def _llenar_campo(locator, texto: str) -> None:
    """Llena un campo de texto escribiendo tecla por tecla en vez de usar
    .fill().

    Confirmado con el error real de una corrida en GitHub Actions
    (03/09/2026): con .fill() el botón "Iniciar" se quedaba deshabilitado
    para siempre (60s de timeout, "element is not enabled"), aunque el
    .fill() de la contraseña no tiró ningún error -- y en la captura de
    depuración el campo salía vacío. Es un problema conocido de los
    formularios Oracle JET (como el de OFSC): sus componentes no siempre
    reconocen el valor puesto por .fill() (no dispara eventos de teclado
    reales) y terminan revirtiendo el campo, así que la validación que
    habilita el botón nunca se cumple. Escribir con press_sequentially()
    sí dispara los eventos reales que el formulario necesita. Se limpia
    el campo antes (por si queda texto de un intento anterior) con
    clear().
    """
    locator.click()
    locator.clear()
    locator.press_sequentially(texto, delay=20)


def _asegurar_filtro_ver(page: Page) -> None:
    """Antes de exportar, asegura que el panel "Ver" tenga "Filtros: *" y la
    casilla "Aplicar jerárquicamente" marcada.

    Confirmado por Valeria (03/09/2026): comparando su export manual contra
    el del robot, la única diferencia era la columna "Recurso" (el técnico
    asignado ese día) -- faltaba solo en el del robot. Ella confirmó que
    basta con que el panel "Ver" tenga esas 2 cosas así (Filtros en "*" y
    "Aplicar jerárquicamente" marcado) para que "Recurso" salga bien en el
    export.
    """
    page.get_by_role("button", name="Ver").first.click()

    casilla_jerarquica = page.locator('oj-checkboxset[data-key="recursively"] input[type="checkbox"]').first
    casilla_jerarquica.wait_for(state="visible")
    if not casilla_jerarquica.is_checked():
        casilla_jerarquica.click()

    selector_filtro = page.locator('oj-select-single[data-key="queue_filter"]')
    valor_actual = selector_filtro.locator("input.oj-searchselect-input").first.input_value()
    if valor_actual.strip() != "*":
        selector_filtro.click()
        page.get_by_role("option", name="*").first.click()

    page.get_by_role("button", name="Aplicar").click()


def _completar_login(page: Page, usuario: str, password: str, intentos: int = 4) -> None:
    """Llena usuario/contraseña y hace clic en "Iniciar", reintentando si
    hace falta.

    Confirmado con captura + HTML reales (02/09/2026): después de mandar
    el formulario de login pueden pasar 3 cosas:
      1. Entra derecho a la consola de despacho.
      2. "Se ha superado el número máximo de sesiones" -- aparece un
         aviso (#notification-message-block) y una casilla #delsession
         ("Suprimir la sesión y conexión de usuario más antigua") que hay
         que marcar antes de reintentar.
      3. Timeout de sesión -- aparece el mismo aviso pero SIN la casilla,
         solo hay que reintentar.
    En los casos 2 y 3 el campo de contraseña queda vacío después del
    intento fallido -- hay que reescribirla antes de cada reintento.
    """
    toolbar = page.locator('[data-ofsc-id="toolbar-date-button-value"]').first
    aviso = page.locator("#notification-message-block")
    casilla_sesion = page.locator("#delsession")

    for intento in range(1, intentos + 1):
        _llenar_campo(page.locator("#username"), usuario)
        _llenar_campo(page.get_by_placeholder("Contraseña").first, password)
        if casilla_sesion.is_visible() and not casilla_sesion.is_checked():
            casilla_sesion.check()
        page.get_by_role("button", name="Iniciar").click()

        # Espera a que pase UNA de las dos cosas que nos importan: se cargó
        # la consola (éxito) o el propio formulario de login mostró un
        # aviso de error -- lo que pase primero.
        try:
            toolbar.or_(aviso).first.wait_for(state="visible", timeout=30_000)
        except Exception:
            pass  # puede que la consola simplemente tarde -- se revisa abajo

        if toolbar.is_visible():
            return  # login OK

        if aviso.is_visible():
            print(f"DEBUG: login intento {intento}/{intentos}, aviso: {aviso.inner_text()!r}")
            continue  # vuelve a llenar el formulario y reintentar

        # Ni consola ni aviso -- probablemente la consola sigue cargando
        # (puede tardar). Le damos el resto del timeout por defecto de la
        # página antes de decidir que falló de verdad.
        return

    print(f"DEBUG: se agotaron los {intentos} reintentos de login sin llegar a la consola.")


def _guardar_debug(page: Page, salida: Path) -> None:
    """No podemos ver la pantalla cuando esto corre en GitHub Actions -- si
    algo falla, guardamos una captura + el HTML de la página en ese
    instante (y la URL/título) para poder ver exactamente dónde se quedó
    en vez de seguir adivinando selectores a ciegas. Se suben como
    artifact del workflow (ver daily.yml, paso "Guardar captura de
    depuración si falla")."""
    debug_dir = salida.parent
    debug_dir.mkdir(parents=True, exist_ok=True)
    try:
        page.screenshot(path=str(debug_dir / "debug_screenshot.png"), full_page=True)
        (debug_dir / "debug_page.html").write_text(page.content(), encoding="utf-8")
        print(f"DEBUG: url actual = {page.url}")
        print(f"DEBUG: titulo actual = {page.title()}")
    except Exception as e2:
        print(f"DEBUG: no se pudo guardar la captura/HTML de depuración: {e2}")


def descargar(salida: Path, headless: bool = True, timeout_ms: int = 60_000, dias_adelante: int = 1) -> None:
    url = os.environ["OFSC_URL"]
    usuario = os.environ["OFSC_USERNAME"]
    password = os.environ["OFSC_PASSWORD"]

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=headless)
        context = browser.new_context(accept_downloads=True)
        page = context.new_page()
        page.set_default_timeout(timeout_ms)

        try:
            page.goto(url)

            # Confirmado con captura real (01/09/2026): la pantalla "Iniciar
            # sesión Oracle Field Service" muestra usuario y contraseña
            # juntos en un solo formulario (no en dos pasos), con un botón
            # "Iniciar" que arranca deshabilitado hasta llenar ambos campos.
            # OJO: la página trae en el DOM un segundo formulario oculto de
            # SSO (id="sso_username"/"sso_password") que también matchea el
            # placeholder -- por eso se usa el id="username" del campo
            # visible en vez del placeholder solo, para no ser ambiguo.
            # _completar_login maneja los reintentos por "máximo de
            # sesiones" / timeout (ver docstring de esa función).
            _completar_login(page, usuario, password)

            # Espera a que cargue la consola de despacho (bucket CALIDAD_CAMPO
            # ya viene seleccionado por defecto al loguearse, según captura).
            page.wait_for_load_state("networkidle")

            # Espera explícita y más generosa (2 min, en vez de los 60s por
            # defecto) a que aparezca el toolbar de la consola de despacho.
            # Esto confirma dos cosas a la vez: que el login funcionó de
            # verdad (si falló, o pidió MFA, o quedó en una pantalla
            # intermedia, este elemento nunca va a aparecer) y que la
            # consola terminó de cargar antes de intentar tocar nada.
            page.locator('[data-ofsc-id="toolbar-date-button-value"]').first.wait_for(
                state="visible", timeout=120_000
            )

            # Confirmado por Valeria (03/09/2026): sin esto, el export del
            # robot trae actividades de otras carteras mezcladas (ver
            # docstring de la función para más detalle).
            _seleccionar_bucket_calidad_campo(page)

            # Pasa al día pedido antes de exportar (por defecto, mañana --
            # así es como Valeria trabaja todos los días: entra, avanza un
            # día, exporta -- pero dias_adelante=0 se queda en hoy, para los
            # cortes de verificación de scraper/verificar_cortes.py).
            _ir_a_dia(page, dias_adelante)

            # Confirmado por Valeria (03/09/2026): sin esto, el export del
            # robot no trae la columna "Recurso" (ver docstring de la
            # función para más detalle).
            _asegurar_filtro_ver(page)

            # Confirmado con el HTML real de la consola de despacho
            # (01/09/2026): el menú "Acciones" del toolbar tiene el ítem
            # "Exportar", que abre un diálogo "Exportación de actividades"
            # con una barra de progreso y dispara la descarga solo al
            # terminar (se ve en el <a id="fileSaveTriggerLink" ...
            # download="Actividades-CALIDAD_CAMPO_01_09_26.xlsx"> del HTML).
            #
            # OJO (corregido 03/09/2026 con el error real de una corrida en
            # GitHub Actions): get_by_title("Acciones") solo no alcanza --
            # hay OTRO botón (el de "más opciones",
            # data-ofsc-id="toolbar-button-more", duplicado además en el
            # panel de abajo) que también usa "Acciones" como título/aria-
            # label. Se excluye ese por su data-ofsc-id para quedarnos solo
            # con el menú "Acciones" real del toolbar.
            page.locator('button[title="Acciones"]:not([data-ofsc-id="toolbar-button-more"])').first.click()
            with page.expect_download(timeout=120_000) as download_info:
                page.locator(
                    '[data-bar-id="dc__top_panel__configured_action_action_link__export_queue"]'
                ).click()
            download = download_info.value

            salida.parent.mkdir(parents=True, exist_ok=True)
            download.save_as(salida)
        except Exception:
            _guardar_debug(page, salida)
            raise
        finally:
            browser.close()

    print(f"OK -> {salida}")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--salida", required=True)
    ap.add_argument("--visible", action="store_true", help="Corre con el navegador visible (para depurar selectores)")
    ap.add_argument(
        "--dias-adelante",
        type=int,
        default=1,
        help="Cuántos días adelante de hoy exportar (default 1 = mañana, como siempre). "
        "0 = hoy mismo (usado por scraper/verificar_cortes.py).",
    )
    args = ap.parse_args()
    descargar(Path(args.salida), headless=not args.visible, dias_adelante=args.dias_adelante)


if __name__ == "__main__":
    main()
