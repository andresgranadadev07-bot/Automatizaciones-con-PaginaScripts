"""
guardar_sesion_webmail.py
Ejecutar UNA SOLA VEZ para guardar la sesion del webmail de Outlook.
Despues, enviar_correo.py la reutilizara automaticamente.

USO: python guardar_sesion_webmail.py
"""
import sys
import time
from pathlib import Path
from playwright.sync_api import sync_playwright

SESSION_FILE = Path(__file__).parent / "session_webmail.json"

print("=" * 60)
print("  GUARDAR SESION WEBMAIL - Outlook Office 365")
print("=" * 60)
print()
print("Se abrira el navegador. Por favor:")
print("  1. Inicia sesion con tu cuenta de Claro")
print("  2. Completa el MFA si lo pide")
print("  3. Espera a que cargue tu bandeja de entrada")
print("  4. Vuelve aqui y presiona ENTER")
print()

with sync_playwright() as pw:
    browser = pw.chromium.launch(
        headless=False,
        args=["--start-maximized"]
    )
    context = browser.new_context(
        viewport={"width": 1400, "height": 900},
    )
    page = context.new_page()

    page.goto("https://outlook.office.com/mail/", wait_until="domcontentloaded")
    print("Navegador abierto. Inicia sesion manualmente...")
    print()
    input(">>> Presiona ENTER cuando tu bandeja de entrada este cargada: ")

    # Guardar sesion
    context.storage_state(path=str(SESSION_FILE))
    print(f"\nSesion guardada en: {SESSION_FILE}")

    # Detectar el selector correcto del boton "Nuevo correo"
    print("\nDetectando selector del boton 'Nuevo correo'...")
    try:
        # Intentar varios selectores comunes del nuevo Outlook web
        selectores = [
            "button[aria-label*='Nuevo correo']",
            "button[aria-label*='New mail']",
            "button[aria-label*='New message']",
            "button[aria-label*='Nuevo mensaje']",
            "[data-icon-name='Compose']",
            "button[title*='Nuevo']",
            "button[title*='New']",
        ]
        encontrado = None
        for sel in selectores:
            try:
                el = page.locator(sel).first
                if el.is_visible(timeout=2000):
                    encontrado = sel
                    print(f"  Encontrado: {sel}")
                    break
            except Exception:
                pass

        if not encontrado:
            # Listar todos los botones visibles para ayudar al debug
            print("  No se encontro automaticamente. Listando botones visibles:")
            buttons = page.locator("button").all()
            for btn in buttons[:20]:
                try:
                    aria = btn.get_attribute("aria-label") or ""
                    title = btn.get_attribute("title") or ""
                    text = btn.inner_text() or ""
                    if aria or title or text:
                        print(f"    aria='{aria}' title='{title}' text='{text[:30]}'")
                except Exception:
                    pass

            print()
            print("Copia el aria-label o title del boton 'Nuevo correo' de la lista de arriba")
            print("y guardalo para actualizar enviar_correo.py")
    except Exception as e:
        print(f"  Error detectando: {e}")

    browser.close()

print("\nListo. Ahora ejecuta: python enviar_correo.py")
