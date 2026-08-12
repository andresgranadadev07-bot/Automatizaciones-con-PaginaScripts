"""
Automatización: Backlog Mantenimiento Occidente
- Login en moduloccot.ngrok.app
- Navega a Back Umm > Mantenimiento
- Toma screenshot de section.content
- Descarga el Excel más reciente
- Envía correo via Outlook Desktop (win32com)
"""

import os
import sys
import time
import glob
import shutil
import logging
from datetime import datetime
from pathlib import Path
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeout

# ── Configuración ──────────────────────────────────────────────────────────────
BASE_DIR        = Path(__file__).parent
SESSION_FILE    = BASE_DIR / "session_outlook.json"   # sesión del sitio web
DOWNLOAD_DIR    = Path(r"C:\Users\38518871\Downloads")
TEMP_DIR        = BASE_DIR / "temp_output"
LOG_FILE        = BASE_DIR / "automation.log"

SITE_URL        = "https://moduloccot.ngrok.app/login"
USUARIO_RED     = "38518871"
CONTRASENA      = "Mt2M69,AG@"

REMITENTE       = "andres.granada@claro.com.co"
ASUNTO_TEMPLATE = "RE: Backlog Mantenimiento Occidente {fecha}"

# Sesion del webmail (outlook.office.com)
SESSION_WEBMAIL = BASE_DIR / "session_webmail.json"

# ── Destinatarios de producción ────────────────────────────────────────────────
DESTINATARIOS = [
    "edinson.reyes@claro.com.co",
    "johan.lopez@claro.com.co",
    "angie.fontecha@claro.com.co",
    "gustavo.garcia@claro.com.co",
    "datacndcali.claro@gnpsa.com",
    "alvaro.borrero@claro.com.co",
    "carlos.caicedo.l@claro.com.co",
    "john.correa@claro.com.co",
    "jose.cruz@claro.com.co",
    "jose.camargo@claro.com.co",
    "fernando.angulo@claro.com.co",
    "fernando.fierro@claro.com.co",
    "carlos.franco@claro.com.co",
    "gessner.freyre@claro.com.co",
    "gabriel.barahona@claro.com.co",
    "andres.gomez.p@claro.com.co",
    "jhonf.gonzalez@claro.com.co",
    "victor.guerrero@claro.com.co",
    "juan.guzman@claro.com.co",
    "henry.sanchez@claro.com.co",
    "pedro.ibarguen@claro.com.co",
    "john.gomez@claro.com.co",
    "johnatan.cabrera@claro.com.co",
    "josue.acosta@claro.com.co",
    "juan.espinosa@claro.com.co",
    "julian.sepulveda@claro.com.co",
    "julio.garzon@claro.com.co",
    "misael.monsalve@claro.com.co",
    "fernando.pabon@claro.com.co",
    "wuilson.parra@claro.com.co",
    "rafael.perdomo@claro.com.co",
    "john.ramirez@claro.com.co",
    "carlos.riosc@claro.com.co",
    "javier.rios@claro.com.co",
    "camilo.rodriguez.h@claro.com.co",
    "edward.rojas@claro.com.co",
    "jose.vargas.o@claro.com.co",
    "nery.vasquez@claro.com.co",
    "francisco.fierro@claro.com.co",
    "calixto.chavez@claro.com.co",
    "c.betancourt@tabascooc.com",
    "e.manuel@tabascooc.com",
    "y.ramirezm@tabascooc.com",
    "h.pastrana@tabascooc.com",
    "m.alzate@tabascooc.com",
    "b.licht@tabascooc.com",
    "Ricardo.PolaniaC@claro.com.co",
    "jorge.gomez@claro.com.co",
    "angela.lopez@claro.com.co",
    "jenny.solarte.s@claro.com.co",
    "diego.marin@claro.com.co",
    "JOSEFINA.RIOS@claro.com.co",
    "Jose.Munoz@claro.com.co",
    "artunduaga.deiver@claro.co",
    "cristian.angaritas@claro.com.co",
    "gina.zuletap@claro.com.co",
    "v.zunigam@tabascooc.com",
    "backoffice.immibague@grupoconectar.co",
    "andres.granada@claro.com.co",
    "diana.aristizabalg@claro.com.co",
]

# True = solo llega a DESTINATARIO_PRUEBA
# False = llega a toda la lista DESTINATARIOS
MODO_PRUEBA         = True
DESTINATARIO_PRUEBA = "andres.granada@claro.com.co"

# ── Logger ─────────────────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler(LOG_FILE, encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ],
)
log = logging.getLogger(__name__)


# ──────────────────────────────────────────────────────────────────────────────
#  PASO 1 – Automatización web con Playwright
# ──────────────────────────────────────────────────────────────────────────────

def get_latest_excel(before_files: set) -> Path | None:
    """Devuelve el Excel más reciente en Downloads que NO estaba antes."""
    time.sleep(8)  # espera a que termine la descarga
    pattern = str(DOWNLOAD_DIR / "*.xls*")
    after_files = set(glob.glob(pattern))
    new_files = after_files - before_files
    if new_files:
        # el más reciente por fecha de modificación
        return Path(max(new_files, key=os.path.getmtime))
    # fallback: el más reciente de todos
    all_xlsx = glob.glob(pattern)
    if all_xlsx:
        return Path(max(all_xlsx, key=os.path.getmtime))
    return None


def run_web_automation() -> tuple[Path, Path]:
    """
    Ejecuta el flujo completo en el navegador.
    Retorna (ruta_screenshot, ruta_excel).
    """
    TEMP_DIR.mkdir(parents=True, exist_ok=True)
    hora_actualizacion = None  # se captura dentro del bloque playwright

    # Snapshot de archivos Excel antes de descargar
    xlsx_before = set(glob.glob(str(DOWNLOAD_DIR / "*.xls*")))

    with sync_playwright() as pw:
        # ── Contexto del navegador ─────────────────────────────────────────
        storage_state = str(SESSION_FILE) if SESSION_FILE.exists() else None
        browser = pw.chromium.launch(
            headless=False,  # visible para debug; cambia a True en producción
            downloads_path=str(DOWNLOAD_DIR),
        )
        context = browser.new_context(
            storage_state=storage_state,
            accept_downloads=True,
            viewport={"width": 1400, "height": 900},
        )
        page = context.new_page()

        # ── Login ──────────────────────────────────────────────────────────
        log.info("Navegando a %s", SITE_URL)
        page.goto(SITE_URL, wait_until="networkidle", timeout=30_000)
        time.sleep(2)  # esperar que el DOM termine de renderizar

        # Si ya hay sesión activa el login puede no aparecer
        if "login" in page.url or page.locator("#usuario_red").is_visible():
            log.info("Llenando formulario de login...")

            # Esperar que los inputs estén listos
            page.locator("#usuario_red").wait_for(state="visible", timeout=10_000)
            time.sleep(1)

            page.fill("#usuario_red", USUARIO_RED)
            time.sleep(0.5)
            page.fill("#contrasena", CONTRASENA)
            time.sleep(0.5)

            # Clic explícito en el botón "Iniciar Sesión"
            log.info("Haciendo clic en botón Iniciar Sesión...")
            btn_login = page.locator("button.btn-floating.btn-primary-floating")
            btn_login.wait_for(state="visible", timeout=10_000)
            btn_login.click()

            # Esperar a que la URL cambie (salir del login)
            page.wait_for_url(lambda url: "login" not in url, timeout=30_000)
            page.wait_for_load_state("networkidle", timeout=30_000)
            time.sleep(3)  # esperar que el dashboard cargue completamente
            log.info("Login completado. URL actual: %s", page.url)

        # Guardar sesión después de login exitoso
        context.storage_state(path=str(SESSION_FILE))
        log.info("Sesión guardada en %s", SESSION_FILE)

        # ── Abrir desplegable Back Umm ─────────────────────────────────────
        log.info("Buscando menú 'Back Umm'...")
        back_umm = page.locator("//a[contains(@class,'nav-link') and .//p[contains(.,'Back Umm')]]")
        back_umm.wait_for(state="visible", timeout=15_000)
        back_umm.click()
        log.info("Desplegable 'Back Umm' abierto.")
        time.sleep(2)  # esperar animación del desplegable

        # ── Clic en Mantenimiento ──────────────────────────────────────────
        # Usar .nav-link específicamente para evitar el conflicto con .flyout-link
        log.info("Navegando a Mantenimiento...")
        mto_link = page.locator('a.nav-link[href="/dashboard/back-umm/mantenimiento"]').first
        mto_link.wait_for(state="visible", timeout=10_000)
        time.sleep(0.5)
        mto_link.click()
        page.wait_for_load_state("networkidle", timeout=30_000)
        time.sleep(4)  # esperar que la tabla y los datos carguen
        log.info("Página Mantenimiento cargada.")

        # ── Esperar y validar hora de última actualización ────────────────
        # La fecha empieza como "Cargando..." — esperar hasta que sea una
        # fecha real válida. Formato esperado: "31 jul 2026 - 07:40"
        hora_actualizacion = None
        try:
            selector_hora = "div.text-muted span[style*='font-weight: 500'], span[style*='font-weight: 500']"
            ESPERA_MAX_FECHA = 60  # segundos máximos esperando que cargue la fecha

            log.info("Esperando que la fecha de actualizacion sea válida (max %ds)...", ESPERA_MAX_FECHA)
            inicio_espera = time.time()

            while time.time() - inicio_espera < ESPERA_MAX_FECHA:
                try:
                    elem = page.locator(selector_hora).first
                    texto = elem.inner_text(timeout=2000).strip()
                except Exception:
                    texto = ""

                # Validar que NO sea un texto de carga y que tenga formato de fecha
                # Formato esperado: "31 jul 2026 - 07:40"
                es_valida = (
                    texto
                    and texto.lower() not in ("cargando...", "cargando", "loading...", "loading", "")
                    and len(texto) > 8
                    and any(c.isdigit() for c in texto)
                )

                if es_valida:
                    hora_actualizacion = texto
                    log.info("Fecha de actualizacion detectada: '%s'", hora_actualizacion)
                    break
                else:
                    restante = int(ESPERA_MAX_FECHA - (time.time() - inicio_espera))
                    log.info("Fecha aun cargando ('%s') — esperando... (%ds restantes)", texto, restante)
                    time.sleep(3)

            if not hora_actualizacion:
                raise RuntimeError(
                    f"La fecha de actualizacion no cargo en {ESPERA_MAX_FECHA}s. "
                    "El sistema puede estar inactivo o sin datos."
                )

            # ── Validar que la fecha sea del día actual ───────────────────
            import datetime as _dt
            hoy_str = _dt.date.today().strftime("%d")  # "31"
            mes_abrevs = {
                "ene":"01","feb":"02","mar":"03","abr":"04","may":"05","jun":"06",
                "jul":"07","ago":"08","sep":"09","oct":"10","nov":"11","dic":"12"
            }
            # Parsear la fecha del texto (ej: "31 jul 2026 - 07:40")
            partes = hora_actualizacion.lower().replace("-", "").split()
            fecha_es_hoy = False
            try:
                dia  = partes[0].zfill(2)
                mes  = mes_abrevs.get(partes[1][:3], "00")
                anio = partes[2]
                fecha_reporte = _dt.date(int(anio), int(mes), int(dia))
                fecha_es_hoy  = (fecha_reporte == _dt.date.today())
                log.info("Fecha del reporte: %s | Hoy: %s | ¿Coincide? %s",
                         fecha_reporte, _dt.date.today(), fecha_es_hoy)
            except Exception as pe:
                log.warning("No se pudo parsear la fecha '%s': %s", hora_actualizacion, pe)

            if not fecha_es_hoy:
                raise RuntimeError(
                    f"La fecha del reporte '{hora_actualizacion}' NO es del dia de hoy. "
                    "El sistema no ha actualizado los datos. No se enviará información desactualizada."
                )

            # ── Comparar con la ejecución anterior ───────────────────────
            hora_anterior_file = BASE_DIR / "ultima_hora_backlog.txt"
            hora_anterior = None
            if hora_anterior_file.exists():
                hora_anterior = hora_anterior_file.read_text(encoding="utf-8").strip()

            if hora_anterior and hora_anterior == hora_actualizacion:
                raise RuntimeError(
                    f"Reporte desactualizado: la hora '{hora_actualizacion}' "
                    f"es igual a la ejecucion anterior. "
                    "Espera a que el sistema actualice el reporte antes de ejecutar de nuevo."
                )

            log.info("Validacion OK: '%s' (anterior: '%s')", hora_actualizacion, hora_anterior)

        except RuntimeError:
            raise
        except Exception as e:
            log.warning("No se pudo verificar la hora de actualizacion: %s — continuando de todas formas", e)

        # ── Screenshot de section.content ─────────────────────────────────
        log.info("Tomando screenshot de section.content...")
        section = page.locator("section.content")
        log.info("Tomando screenshot de section.content...")
        section = page.locator("section.content")
        section.wait_for(state="visible", timeout=15_000)
        time.sleep(3)  # esperar render completo de tablas/gráficas

        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        screenshot_path = TEMP_DIR / f"backlog_mto_{ts}.png"
        section.screenshot(path=str(screenshot_path))
        log.info("Screenshot guardado: %s", screenshot_path)

        # ── Descargar Excel ────────────────────────────────────────────────
        log.info("Descargando Excel...")
        btn_excel = page.locator("button.btn-download-mto")
        btn_excel.wait_for(state="visible", timeout=10_000)
        time.sleep(1)
        with page.expect_download(timeout=60_000) as dl_info:
            btn_excel.click()
        download = dl_info.value
        suggested = download.suggested_filename or f"backlog_mto_{ts}.xlsx"
        excel_dest = DOWNLOAD_DIR / suggested
        download.save_as(str(excel_dest))
        time.sleep(3)  # esperar escritura completa del archivo
        log.info("Excel descargado: %s", excel_dest)

        # ── Cierre ─────────────────────────────────────────────────────────
        context.close()
        browser.close()

    # Guardar la hora de actualizacion para comparar en la siguiente ejecucion
    if hora_actualizacion:
        hora_anterior_file = BASE_DIR / "ultima_hora_backlog.txt"
        hora_anterior_file.write_text(hora_actualizacion, encoding="utf-8")
        log.info("Hora guardada para proxima validacion: %s", hora_actualizacion)

    return screenshot_path, excel_dest


# ──────────────────────────────────────────────────────────────────────────────
#  PASO 2 – Envío de correo via webmail (outlook.office.com + Playwright)
# ──────────────────────────────────────────────────────────────────────────────

def send_email_outlook(screenshot_path: Path, excel_path: Path, use_real_recipients: bool = False):
    """
    Envía el correo via outlook.office.com usando Playwright.
    No depende del Outlook clásico — funciona con el nuevo Outlook.
    Adjunta el screenshot (imagen embebida) y el Excel.
    """
    from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout

    fecha_asunto = datetime.now().strftime("%B-%d-%Y")
    asunto = ASUNTO_TEMPLATE.format(fecha=fecha_asunto)
    fecha_legible = datetime.now().strftime("%d/%m/%Y %H:%M")

    destinatarios = DESTINATARIOS if use_real_recipients else [DESTINATARIO_PRUEBA]
    destinatarios_str = "; ".join(destinatarios)

    modo = "PRODUCCION" if use_real_recipients else "PRUEBA"
    log.info("Enviando correo (%s) -> %s", modo, destinatarios_str)

    storage_state = str(SESSION_WEBMAIL) if SESSION_WEBMAIL.exists() else None

    with sync_playwright() as pw:
        browser = pw.chromium.launch(
            headless=True,
            args=["--disable-blink-features=AutomationControlled"]
        )
        context = browser.new_context(
            storage_state=storage_state,
            viewport={"width": 1600, "height": 1000},
        )
        page = context.new_page()

        # ── Abrir webmail ──────────────────────────────────────────────────
        log.info("Abriendo outlook.office.com...")
        page.goto("https://outlook.office.com/mail/", wait_until="domcontentloaded", timeout=30000)
        import time as _time
        _time.sleep(3)

        # ── Login si es necesario ──────────────────────────────────────────
        if "login" in page.url or "microsoftonline" in page.url:
            log.info("Sesion expirada, reautenticando...")
            try:
                page.wait_for_selector("input[type='email']", timeout=10000)
                page.fill("input[type='email']", "38518871@claro.com.co")
                page.click("input[type='submit']")
                _time.sleep(2)
                page.wait_for_selector("input[type='password']", timeout=10000)
                page.fill("input[type='password']", CONTRASENA)
                page.click("input[type='submit']")
                _time.sleep(3)
                try:
                    page.click("input[type='submit']", timeout=5000)
                    _time.sleep(2)
                except PWTimeout:
                    pass
                page.wait_for_url("**/mail/**", timeout=30000)
                context.storage_state(path=str(SESSION_WEBMAIL))
                log.info("Login completado y sesion guardada")
            except Exception as e:
                log.error("Error en login: %s", e)
                log.error("Ejecuta guardar_sesion_webmail.py para renovar la sesion")
                browser.close()
                return

        if "outlook.office.com" not in page.url:
            log.error("URL inesperada: %s", page.url)
            browser.close()
            return

        log.info("Webmail cargado correctamente")
        _time.sleep(4)  # esperar que cargue completamente el inbox

        # Esperar que aparezca el boton de nuevo correo (puede tardar en headless)
        try:
            page.wait_for_selector(
                "button[aria-label='Correo nuevo']",
                state="visible",
                timeout=20000
            )
        except Exception:
            # Intentar recargar si no aparece
            log.info("Recargando pagina para forzar render completo...")
            page.reload(wait_until="domcontentloaded")
            _time.sleep(5)

        # ── Nuevo correo ───────────────────────────────────────────────────
        page.locator("button[aria-label='Correo nuevo']").first.wait_for(state="visible", timeout=20000)
        page.locator("button[aria-label='Correo nuevo']").first.click()
        _time.sleep(2)

        # ── Para ──────────────────────────────────────────────────────────
        campo_para = page.locator("div[aria-label='Para']").first
        campo_para.wait_for(state="visible", timeout=10000)
        campo_para.click()
        _time.sleep(0.5)
        page.keyboard.type(destinatarios_str)
        _time.sleep(0.5)
        page.keyboard.press("Tab")
        _time.sleep(1)
        log.info("Destinatarios: %s", destinatarios_str)

        # ── Asunto ────────────────────────────────────────────────────────
        campo_asunto = page.locator("input[aria-label='Asunto']").first
        campo_asunto.wait_for(state="visible", timeout=5000)
        campo_asunto.fill(asunto)

        # ── Cuerpo (antes de la firma) ────────────────────────────────────
        cuerpo_div = page.locator("div[aria-label='Cuerpo del mensaje']").first
        cuerpo_div.wait_for(state="visible", timeout=5000)
        cuerpo_div.click()
        _time.sleep(0.5)
        page.keyboard.press("Control+Home")
        _time.sleep(0.3)
        page.keyboard.type("Coordial Saludo,")
        page.keyboard.press("Enter")
        page.keyboard.press("Enter")
        page.keyboard.type(
            f"Se adjunta el reporte de Backlog Mantenimiento Occidente "
            f"correspondiente a la fecha {fecha_legible}."
        )
        page.keyboard.press("Enter")
        page.keyboard.press("Enter")

        # ── Adjuntar screenshot ────────────────────────────────────────────
        log.info("Adjuntando screenshot...")
        try:
            btn_adj = page.locator("button[aria-label='Adjuntar archivo']").first
            btn_adj.wait_for(state="visible", timeout=5000)
            with page.expect_file_chooser(timeout=10000) as fc_info:
                btn_adj.click()
                _time.sleep(0.5)
                try:
                    op = page.locator("span:has-text('Examinar este equipo')").first
                    if op.is_visible(timeout=2000):
                        op.click()
                except Exception:
                    pass
            fc_info.value.set_files(str(screenshot_path.resolve()))
            _time.sleep(4)
            log.info("Screenshot adjuntado")
        except Exception as e:
            log.warning("No se pudo adjuntar screenshot: %s", e)

        # ── Adjuntar Excel ─────────────────────────────────────────────────
        log.info("Adjuntando Excel...")
        try:
            btn_adj2 = page.locator("button[aria-label='Adjuntar archivo']").first
            btn_adj2.wait_for(state="visible", timeout=5000)
            with page.expect_file_chooser(timeout=10000) as fc_info2:
                btn_adj2.click()
                _time.sleep(0.5)
                try:
                    op2 = page.locator("span:has-text('Examinar este equipo')").first
                    if op2.is_visible(timeout=2000):
                        op2.click()
                except Exception:
                    pass
            fc_info2.value.set_files(str(excel_path.resolve()))
            _time.sleep(5)
            log.info("Excel adjuntado")
        except Exception as e:
            log.warning("No se pudo adjuntar Excel: %s", e)

        # ── Enviar ─────────────────────────────────────────────────────────
        btn_enviar = page.locator("button[aria-label='Enviar']").first
        btn_enviar.wait_for(state="visible", timeout=5000)
        btn_enviar.click()
        _time.sleep(4)

        context.storage_state(path=str(SESSION_WEBMAIL))
        browser.close()

    log.info("Correo enviado a: %s", destinatarios_str)


# ──────────────────────────────────────────────────────────────────────────────
#  MAIN
# ──────────────────────────────────────────────────────────────────────────────

def main():
    log.info("=" * 60)
    log.info("INICIO DE AUTOMATIZACIÓN - %s", datetime.now().strftime("%d/%m/%Y %H:%M"))
    log.info("=" * 60)

    try:
        screenshot_path, excel_path = run_web_automation()
    except PlaywrightTimeout as e:
        log.error("Timeout en Playwright: %s", e)
        sys.exit(1)
    except Exception as e:
        log.exception("Error en automatización web: %s", e)
        sys.exit(1)

    try:
        # Ejecutar el envío como proceso separado para evitar conflictos
        # entre las dos sesiones de Playwright (la de backlog y la del correo)
        import subprocess
        script_envio = str(BASE_DIR / "enviar_backlog.py")
        resultado = subprocess.run(
            [sys.executable, script_envio, str(screenshot_path), str(excel_path)],
            capture_output=False,  # mostrar output en tiempo real
            text=True,
        )
        if resultado.returncode != 0:
            log.error("Error en el envio del correo (codigo %d)", resultado.returncode)
            sys.exit(1)
    except Exception as e:
        log.exception("Error enviando correo: %s", e)
        sys.exit(1)

    log.info("AUTOMATIZACIÓN COMPLETADA EXITOSAMENTE.")


if __name__ == "__main__":
    main()