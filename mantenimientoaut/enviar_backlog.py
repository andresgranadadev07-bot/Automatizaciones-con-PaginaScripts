"""
enviar_backlog.py
Envía el correo de Backlog Mantenimiento Occidente via webmail de Outlook
(outlook.office.com) usando Playwright. No depende de COM ni de SMTP.

Recibe como argumentos la ruta del screenshot y del Excel:
  python enviar_backlog.py <ruta_screenshot> <ruta_excel>

Si no recibe argumentos busca los archivos mas recientes en las rutas por defecto.

USO:
  python enviar_backlog.py
  python enviar_backlog.py "C:/ruta/screenshot.png" "C:/ruta/backlog.xlsx"
"""

import sys
import os
import builtins
import time
import glob
from pathlib import Path
from datetime import datetime

# UTF-8 y flush automatico en consola Windows
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

_orig_print = builtins.print
def print(*args, **kwargs):
    kwargs.setdefault("flush", True)
    _orig_print(*args, **kwargs)

# ─────────────────────────────────────────────────────────────────────────────
# CONFIGURACION
# ─────────────────────────────────────────────────────────────────────────────

BASE_DIR     = Path(__file__).parent
# Sesion compartida — todos los scripts de envio usan la misma sesion
# Si expira, ejecuta: python guardar_sesion_webmail.py en aut-afectacion
SESSION_FILE = Path(__file__).parent.parent / "aut-afectacion" / "session_webmail.json"
TEMP_DIR     = BASE_DIR / "temp_output"
DOWNLOAD_DIR = Path(r"C:\Users\38518871\Downloads")

USUARIO  = "38518871@claro.com.co"
PASSWORD = "Mt2M69,AG@"

ASUNTO_TEMPLATE = "RE: Backlog Mantenimiento Occidente {fecha}"

DESTINATARIOS_PRODUCCION = [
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
# False = llega a todos en DESTINATARIOS_PRODUCCION
MODO_PRUEBA         = False
DESTINATARIO_PRUEBA = "andres.granada@claro.com.co"

# ─────────────────────────────────────────────────────────────────────────────
# BUSCAR ARCHIVOS MAS RECIENTES (si no se pasan por argumento)
# ─────────────────────────────────────────────────────────────────────────────

def buscar_screenshot_reciente() -> Path | None:
    """Busca el screenshot mas reciente en temp_output."""
    patron = str(TEMP_DIR / "backlog_mto_*.png")
    archivos = glob.glob(patron)
    if archivos:
        return Path(max(archivos, key=os.path.getmtime))
    return None

def buscar_excel_reciente() -> Path | None:
    """Busca el Excel de mantenimiento más reciente en Downloads (nombre: mantenimiento_*.csv o .xlsx)."""
    for patron in ["mantenimiento_*.csv", "mantenimiento_*.xlsx", "mantenimiento_*.xls"]:
        archivos = [f for f in glob.glob(str(DOWNLOAD_DIR / patron)) if not f.endswith(".crdownload")]
        if archivos:
            return Path(max(archivos, key=os.path.getmtime))
    return None

# ─────────────────────────────────────────────────────────────────────────────
# ENVIO VIA WEBMAIL
# ─────────────────────────────────────────────────────────────────────────────

def enviar_correo(screenshot_path: Path, excel_path: Path) -> bool:
    from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout

    if not screenshot_path.exists():
        print(f"ERROR: Screenshot no encontrado: {screenshot_path}")
        return False
    if not excel_path.exists():
        print(f"ERROR: Excel no encontrado: {excel_path}")
        return False

    destinatarios = [DESTINATARIO_PRUEBA] if MODO_PRUEBA else DESTINATARIOS_PRODUCCION
    fecha_asunto  = datetime.now().strftime("%B-%d-%Y")
    fecha_legible = datetime.now().strftime("%d/%m/%Y %H:%M")
    asunto = ASUNTO_TEMPLATE.format(fecha=fecha_asunto)

    modo = "PRUEBA" if MODO_PRUEBA else "PRODUCCION"
    print(f"Enviando correo ({modo}) -> {'; '.join(destinatarios)}")

    storage_state = str(SESSION_FILE) if SESSION_FILE.exists() else None

    with sync_playwright() as pw:
        browser = pw.chromium.launch(
            headless=False,  # headless=True no renderiza el boton de Correo nuevo en Outlook web
            args=["--disable-blink-features=AutomationControlled"]
        )
        context = browser.new_context(
            storage_state=storage_state,
            viewport={"width": 1600, "height": 1000},
        )
        page = context.new_page()

        # ── Abrir webmail ────────────────────────────────────────────────
        print("Abriendo outlook.office.com...")
        page.goto("https://outlook.office.com/mail/", wait_until="domcontentloaded", timeout=30000)
        time.sleep(3)

        # ── Login si es necesario ────────────────────────────────────────
        if "login" in page.url or "microsoftonline" in page.url:
            print("Sesion expirada, haciendo login...")
            try:
                page.wait_for_selector("input[type='email']", timeout=10000)
                page.fill("input[type='email']", USUARIO)
                page.click("input[type='submit']")
                time.sleep(2)
                page.wait_for_selector("input[type='password']", timeout=10000)
                page.fill("input[type='password']", PASSWORD)
                page.click("input[type='submit']")
                time.sleep(3)
                try:
                    page.click("input[type='submit']", timeout=5000)
                    time.sleep(2)
                except PWTimeout:
                    pass
                # Esperar cualquier dominio de Outlook
                page.wait_for_url(lambda u: "outlook" in u, timeout=30000)
                context.storage_state(path=str(SESSION_FILE))
                print("Login completado y sesion guardada")
            except Exception as e:
                print(f"ERROR en login: {e}")
                print("Ejecuta: python guardar_sesion_webmail.py en la carpeta aut-afectacion")
                browser.close()
                return False

        # Verificar que estamos en Outlook (acepta office.com y cloud.microsoft)
        if "outlook" not in page.url:
            print(f"URL inesperada: {page.url}")
            browser.close()
            return False

        print("Webmail cargado")
        time.sleep(4)

        # ── Navegar a Inicio para asegurar que el ribbon con 'Correo nuevo' este visible ──
        try:
            btn_inicio = page.locator("//button[.//span[normalize-space()='Inicio']]").first
            if btn_inicio.is_visible(timeout=3000):
                btn_inicio.click()
                time.sleep(2)
                print("Navegado a Inicio")
        except Exception:
            pass  # si no aparece, continuamos igual

        # ── Esperar boton Correo nuevo ───────────────────────────────────
        try:
            page.wait_for_selector("button[aria-label='Correo nuevo']", state="visible", timeout=20000)
        except Exception:
            print("Recargando pagina...")
            page.reload(wait_until="domcontentloaded")
            time.sleep(5)
            # Intentar navegar a Inicio de nuevo tras el reload
            try:
                btn_inicio2 = page.locator("//button[.//span[normalize-space()='Inicio']]").first
                if btn_inicio2.is_visible(timeout=5000):
                    btn_inicio2.click()
                    time.sleep(2)
            except Exception:
                pass

        # ── Nuevo correo ─────────────────────────────────────────────────
        print("Abriendo nuevo mensaje...")
        try:
            page.locator("button[aria-label='Correo nuevo']").first.wait_for(state="visible", timeout=20000)
            page.locator("button[aria-label='Correo nuevo']").first.click()
            time.sleep(2)
        except PWTimeout:
            print("ERROR: No se encontro el boton 'Correo nuevo'")
            browser.close()
            return False

        # ── Para ─────────────────────────────────────────────────────────
        print("Rellenando destinatarios...")
        try:
            campo_para = page.locator("div[aria-label='Para']").first
            campo_para.wait_for(state="visible", timeout=10000)
            campo_para.click()
            time.sleep(0.5)
            page.keyboard.type("; ".join(destinatarios))
            time.sleep(0.5)
            page.keyboard.press("Tab")
            time.sleep(1)
            print(f"  {len(destinatarios)} destinatario(s)")
        except PWTimeout:
            print("ERROR: No se encontro el campo Para")
            browser.close()
            return False

        # ── Asunto ───────────────────────────────────────────────────────
        print("Rellenando asunto...")
        try:
            page.locator("input[aria-label='Asunto']").first.wait_for(state="visible", timeout=5000)
            page.locator("input[aria-label='Asunto']").first.fill(asunto)
        except Exception as e:
            print(f"WARNING asunto: {e}")

        # ── Cuerpo (antes de la firma) ───────────────────────────────────
        print("Rellenando cuerpo...")
        try:
            # Copiar imagen al portapapeles ANTES de escribir el texto
            # para tenerla lista y pegarla justo después
            imagen_en_portapapeles = False
            try:
                from PIL import Image
                import win32clipboard, io

                img = Image.open(str(screenshot_path.resolve()))
                output = io.BytesIO()
                img.convert("RGB").save(output, "BMP")
                bmp_data = output.getvalue()[14:]
                output.close()

                win32clipboard.OpenClipboard()
                win32clipboard.EmptyClipboard()
                win32clipboard.SetClipboardData(win32clipboard.CF_DIB, bmp_data)
                win32clipboard.CloseClipboard()
                imagen_en_portapapeles = True
                print("Imagen lista en portapapeles")
            except Exception as e:
                print(f"WARNING preparando imagen: {e}")

            cuerpo_div = page.locator("div[aria-label='Cuerpo del mensaje']").first
            cuerpo_div.wait_for(state="visible", timeout=5000)
            cuerpo_div.click()
            time.sleep(0.5)
            # Ir al inicio — antes de la firma
            page.keyboard.press("Control+Home")
            time.sleep(0.3)
            page.keyboard.type("Coordial Saludo,")
            page.keyboard.press("Enter")
            page.keyboard.press("Enter")
            page.keyboard.type(
                f"Se adjunta el reporte de Backlog Mantenimiento Occidente "
                f"correspondiente a la fecha {fecha_legible}."
            )
            page.keyboard.press("Enter")
            page.keyboard.press("Enter")

            # Pegar imagen aquí, justo después del texto y antes de la firma
            if imagen_en_portapapeles:
                page.keyboard.press("Control+v")
                time.sleep(2)
                page.keyboard.press("Enter")
                print("Screenshot pegado debajo del texto")

        except Exception as e:
            print(f"WARNING cuerpo: {e}")

        # ── Adjuntar Excel ───────────────────────────────────────────────
        print(f"Adjuntando Excel: {excel_path.name}...")
        try:
            btn_adj2 = page.locator("button[aria-label='Adjuntar archivo']").first
            btn_adj2.wait_for(state="visible", timeout=5000)
            with page.expect_file_chooser(timeout=10000) as fc_info2:
                btn_adj2.click()
                time.sleep(0.5)
                try:
                    op2 = page.locator("span:has-text('Examinar este equipo')").first
                    if op2.is_visible(timeout=2000):
                        op2.click()
                except Exception:
                    pass
            fc_info2.value.set_files(str(excel_path.resolve()))
            time.sleep(5)
            print("Excel adjuntado")
        except Exception as e:
            print(f"WARNING excel: {e}")

        # ── Enviar ───────────────────────────────────────────────────────
        print("Enviando...")
        try:
            page.locator("button[aria-label='Enviar']").first.wait_for(state="visible", timeout=5000)
            page.locator("button[aria-label='Enviar']").first.click()
            time.sleep(4)
        except PWTimeout:
            print("ERROR: No se encontro el boton Enviar")
            browser.close()
            return False

        context.storage_state(path=str(SESSION_FILE))
        browser.close()

    print(f"Correo enviado exitosamente")
    print(f"  Asunto : {asunto}")
    print(f"  Para   : {'; '.join(destinatarios)}")
    return True


# ─────────────────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    print("=" * 60)
    print("  ENVIO BACKLOG MANTENIMIENTO OCCIDENTE")
    print("=" * 60)

    # Obtener rutas por argumento o buscar los mas recientes
    if len(sys.argv) >= 3:
        screenshot_path = Path(sys.argv[1])
        excel_path      = Path(sys.argv[2])
    else:
        print("Buscando archivos mas recientes...")
        screenshot_path = buscar_screenshot_reciente()
        excel_path      = buscar_excel_reciente()
        if not screenshot_path:
            print("ERROR: No se encontro screenshot en temp_output/")
            sys.exit(1)
        if not excel_path:
            print("ERROR: No se encontro Excel en Downloads/")
            sys.exit(1)
        print(f"Screenshot: {screenshot_path}")
        print(f"Excel     : {excel_path}")

    try:
        ok = enviar_correo(screenshot_path, excel_path)
    except Exception as e:
        print(f"ERROR: {e}")
        import traceback
        traceback.print_exc()
        ok = False

    sys.exit(0 if ok else 1)
