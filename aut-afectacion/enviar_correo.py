"""
enviar_correo.py
Envía el Excel de Seguimiento por correo usando el webmail de Outlook
(outlook.office.com) via Playwright. No depende de COM ni de SMTP.
Funciona aunque el nuevo Outlook haya reemplazado al clásico.

USO: python enviar_correo.py
REQUISITO: pip install playwright  |  playwright install chromium
"""

import sys
import os
import builtins
import time
import json
from pathlib import Path
from datetime import date, timedelta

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

EXCEL_PATH = (
    r"D:\OneDrive - Comunicacion Celular S.A.- Comcel S.A"
    r"\Escritorio\afectacion y desempeño"
    r"\Seguimiento_de_Reporting_Afectación_y_Desempeño_2025 - copia.xlsx"
)

# Credenciales del webmail
USUARIO  = "38518871@claro.com.co"
PASSWORD = "Mt2M69,AG@"

# Sesion guardada para no hacer login cada vez
SESSION_FILE = Path(__file__).parent / "session_webmail.json"

DESTINATARIOS_PRODUCCION = [
    "diana.aristizabalg@claro.com.co",
    "william.sandoval@claro.com.co",
    "fernando.angulo@claro.com.co",
    "edwin.victoria@claro.com.co",
    "luz.sanchez@claro.com.co",
    "juan.espinosa@claro.com.co",
    "camilo.rodriguez.h@claro.com.co",
    "andres.granada@claro.com.co",
]

# True = solo llega a DESTINATARIO_PRUEBA (para probar)
# False = llega a toda la lista DESTINATARIOS_PRODUCCION
MODO_PRUEBA         = False
DESTINATARIO_PRUEBA = "andres.granada@claro.com.co"

# ─────────────────────────────────────────────────────────────────────────────
# HELPERS DE FECHA
# ─────────────────────────────────────────────────────────────────────────────

MESES = {
    1:"enero",2:"febrero",3:"marzo",4:"abril",5:"mayo",6:"junio",
    7:"julio",8:"agosto",9:"septiembre",10:"octubre",11:"noviembre",12:"diciembre"
}

def texto_ayer() -> str:
    hoy  = date.today()
    ayer = hoy - timedelta(days=3 if hoy.weekday() == 0 else 1)
    return f"{ayer.day} de {MESES[ayer.month]} del {ayer.year}"

def texto_hoy_asunto() -> str:
    hoy = date.today()
    return f"{MESES[hoy.month].capitalize()} - {hoy.day} - {hoy.year}"

# ─────────────────────────────────────────────────────────────────────────────
# ENVIO VIA WEBMAIL (Playwright)
# ─────────────────────────────────────────────────────────────────────────────

def enviar_correo(excel_path: str = EXCEL_PATH) -> bool:
    from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout

    if not Path(excel_path).exists():
        print(f"ERROR: Excel no encontrado:\n   {excel_path}")
        return False

    destinatarios = [DESTINATARIO_PRUEBA] if MODO_PRUEBA else DESTINATARIOS_PRODUCCION
    asunto = f"RE:  Seguimiento de Reporting afectacion y desempeno ({texto_hoy_asunto()})"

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

        # ── Ir al webmail ────────────────────────────────────────────────
        print("Abriendo outlook.office.com...")
        page.goto("https://outlook.office.com/mail/", wait_until="domcontentloaded", timeout=30000)
        time.sleep(3)

        # ── Login si es necesario (sesion expirada o primera vez) ────────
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

                # "Mantener sesion" — aceptar
                try:
                    page.click("input[type='submit']", timeout=5000)
                    time.sleep(2)
                except PWTimeout:
                    pass

                page.wait_for_url(lambda u: "outlook" in u, timeout=30000)
                context.storage_state(path=str(SESSION_FILE))
                print("Login completado y sesion guardada")

            except Exception as e:
                print(f"ERROR en login: {e}")
                print("Ejecuta primero: python guardar_sesion_webmail.py")
                browser.close()
                return False

        # Verificar que cargó el inbox
        if "outlook" not in page.url:
            print(f"URL inesperada: {page.url}")
            browser.close()
            return False

        print("Webmail cargado correctamente")
        time.sleep(4)  # esperar que cargue completamente el inbox

        # ── Navegar a Inicio para asegurar que el ribbon con 'Correo nuevo' este visible ──
        try:
            btn_inicio = page.locator("//button[.//span[normalize-space()='Inicio']]").first
            if btn_inicio.is_visible(timeout=3000):
                btn_inicio.click()
                time.sleep(2)
                print("Navegado a Inicio")
        except Exception:
            pass

        # ── Esperar que aparezca el boton de nuevo correo ────────────────
        try:
            page.wait_for_selector(
                "button[aria-label='Correo nuevo']",
                state="visible",
                timeout=20000
            )
        except Exception:
            print("Recargando pagina para forzar render...")
            page.reload(wait_until="domcontentloaded")
            time.sleep(5)
            try:
                btn_inicio2 = page.locator("//button[.//span[normalize-space()='Inicio']]").first
                if btn_inicio2.is_visible(timeout=5000):
                    btn_inicio2.click()
                    time.sleep(2)
            except Exception:
                pass

        # ── Nuevo mensaje ────────────────────────────────────────────────
        print("Abriendo nuevo mensaje...")
        try:
            nuevo = page.locator("button[aria-label='Correo nuevo']").first
            nuevo.wait_for(state="visible", timeout=20000)
            nuevo.click()
            time.sleep(2)
        except PWTimeout:
            print("ERROR: No se encontro el boton 'Correo nuevo'")
            browser.close()
            return False

        # ── Rellenar Para ────────────────────────────────────────────────
        print("Rellenando destinatarios...")
        try:
            campo_para = page.locator("div[aria-label='Para']").first
            campo_para.wait_for(state="visible", timeout=10000)
            campo_para.click()
            time.sleep(0.5)
            # Escribir todos los destinatarios de una vez separados por punto y coma
            # y terminar con Tab para que Outlook los procese todos
            todos = "; ".join(destinatarios)
            page.keyboard.type(todos)
            time.sleep(0.5)
            page.keyboard.press("Tab")
            time.sleep(1)
            print(f"  {len(destinatarios)} destinatario(s) agregado(s)")
        except PWTimeout:
            print("ERROR: No se encontro el campo Para")
            browser.close()
            return False

        # ── Rellenar Asunto ──────────────────────────────────────────────
        print("Rellenando asunto...")
        try:
            campo_asunto = page.locator("input[aria-label='Asunto']").first
            campo_asunto.wait_for(state="visible", timeout=5000)
            campo_asunto.fill(asunto)
        except Exception as e:
            print(f"WARNING: No se pudo rellenar asunto: {e}")

        # ── Rellenar cuerpo ──────────────────────────────────────────────
        print("Rellenando cuerpo...")
        try:
            cuerpo_div = page.locator("div[aria-label='Cuerpo del mensaje']").first
            cuerpo_div.wait_for(state="visible", timeout=5000)
            cuerpo_div.click()
            time.sleep(0.5)
            # Ir al inicio del cuerpo (antes de la firma)
            page.keyboard.press("Control+Home")
            time.sleep(0.3)
            # Escribir el texto y dejar espacio antes de la firma
            page.keyboard.type("Buen Día,")
            page.keyboard.press("Enter")
            page.keyboard.press("Enter")
            page.keyboard.type(
                f"Seguimiento del Backlog por Afectación y Desempeño "
                f"desde el 16 de junio hasta el día de ayer ({texto_ayer()})."
            )
            page.keyboard.press("Enter")
            page.keyboard.press("Enter")
        except Exception as e:
            print(f"WARNING: No se pudo rellenar cuerpo: {e}")

        # ── Adjuntar Excel ───────────────────────────────────────────────
        print(f"Adjuntando Excel: {Path(excel_path).name}...")
        try:
            btn_adjuntar = page.locator("button[aria-label='Adjuntar archivo']").first
            btn_adjuntar.wait_for(state="visible", timeout=5000)

            # Usar expect_file_chooser ANTES de hacer clic en el botón
            # para capturar el diálogo que se abre
            with page.expect_file_chooser(timeout=10000) as fc_info:
                btn_adjuntar.click()
                time.sleep(0.5)
                # Si aparece un submenú, hacer clic en "Examinar este equipo"
                try:
                    opcion_local = page.locator("span:has-text('Examinar este equipo')").first
                    if opcion_local.is_visible(timeout=2000):
                        opcion_local.click()
                except Exception:
                    pass  # si no hay submenu, el file chooser ya se abrio

            fc = fc_info.value
            fc.set_files(str(Path(excel_path).resolve()))
            time.sleep(5)  # esperar que suba el archivo
            print("Excel adjuntado")
        except Exception as e:
            print(f"WARNING: No se pudo adjuntar el archivo: {e}")
            print("El correo se enviara sin adjunto")

        # ── Enviar ───────────────────────────────────────────────────────
        print("Enviando...")
        try:
            btn_enviar = page.locator("button[aria-label='Enviar']").first
            btn_enviar.wait_for(state="visible", timeout=5000)
            btn_enviar.click()
            time.sleep(4)
            print("Correo enviado exitosamente via webmail")
        except PWTimeout:
            print("ERROR: No se encontro el boton Enviar")
            browser.close()
            return False

        # Guardar sesion actualizada
        context.storage_state(path=str(SESSION_FILE))
        browser.close()

    print(f"  Asunto : {asunto}")
    print(f"  Para   : {'; '.join(destinatarios)}")
    print(f"  Adjunto: {Path(excel_path).name}")
    return True


# ─────────────────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    print("=" * 60)
    print("  ENVIO DE CORREO - Seguimiento Afectacion y Desempeno")
    print("=" * 60)
    print(f"Hoy  : {date.today().strftime('%d/%m/%Y')}")
    print(f"Ayer : {texto_ayer()}")
    print(f"Excel: {EXCEL_PATH}")

    try:
        ok = enviar_correo()
    except Exception as e:
        print(f"ERROR: {e}")
        import traceback
        traceback.print_exc()
        ok = False

    sys.exit(0 if ok else 1)
