"""
guardar_sesion.py
─────────────────────────────────────────────────────────────
Ejecuta este script UNA SOLA VEZ para guardar la sesión de
Microsoft / SharePoint en 'estado.json'.

Pasos:
  1. pip install playwright
  2. playwright install chromium
  3. python guardar_sesion.py
  4. Inicia sesión manualmente en el navegador que se abre.
  5. Presiona ENTER en la consola cuando ya estés logueado.
  6. Listo → 'estado.json' queda guardado para el bot.
─────────────────────────────────────────────────────────────
"""

from playwright.sync_api import sync_playwright
import os

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SHAREPOINT_URL = (
    "https://claromovilco.sharepoint.com/_layouts/15/sharepoint.aspx"
    "?q=test&v=%2Fsearch"
)

SESSION_FILE = os.path.join(BASE_DIR, "estado.json")


def main():
    print("=" * 60)
    print("  GUARDADO DE SESIÓN SHAREPOINT (Playwright)")
    print("=" * 60)
    print()

    with sync_playwright() as p:
        # Lanzar navegador VISIBLE para que puedas hacer login manual
        browser = p.chromium.launch(headless=False, slow_mo=50)
        context = browser.new_context(
            viewport={"width": 1280, "height": 800},
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/120.0.0.0 Safari/537.36"
            ),
        )
        page = context.new_page()

        print(f"→ Abriendo SharePoint: {SHAREPOINT_URL}")
        page.goto(SHAREPOINT_URL, wait_until="domcontentloaded")

        print()
        print("╔══════════════════════════════════════════════════╗")
        print("║  Inicia sesión con tu cuenta Microsoft en el     ║")
        print("║  navegador que se acaba de abrir.                ║")
        print("║                                                  ║")
        print("║  Cuando ya estés dentro de SharePoint y todo     ║")
        print("║  haya cargado correctamente, regresa aquí y      ║")
        print("║  presiona ENTER para guardar la sesión.          ║")
        print("╚══════════════════════════════════════════════════╝")
        print()
        input("  >>> Presiona ENTER cuando estés logueado en SharePoint: ")

        # Guardar cookies + localStorage + sessionStorage
        context.storage_state(path=SESSION_FILE)

        print()
        print(f"✅ Sesión guardada exitosamente en: {os.path.abspath(SESSION_FILE)}")
        print()
        print("  Ya puedes ejecutar ot2.py normalmente.")
        print("  No necesitas repetir este paso a menos que Microsoft")
        print("  cierre tu sesión (generalmente dura semanas/meses).")

        browser.close()


if __name__ == "__main__":
    main()