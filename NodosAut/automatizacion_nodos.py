"""
Automatización: NodosIncorrectos.xlsx → Diagnosticador Residencial
"""

import asyncio
import subprocess
import sys
import os
from playwright.async_api import async_playwright, TimeoutError as PlaywrightTimeout
import openpyxl

# ─────────────────────────────────────────────
# CONFIGURACIÓN
# ─────────────────────────────────────────────
EXCEL_PATH = r"D:\OneDrive - Comunicacion Celular S.A.- Comcel S.A\Escritorio\AutsAndres\NodosAut\NodosIncorrectos.xlsx"
URL        = "http://100.123.246.38/diagnosticador/residencial/"
USUARIO    = "38101491"
CONTRASENA = "Septem23()"

REINICIAR_CADA   = 5
ESPERA_RESULTADO = 50
ESPERA_PAGINA    = 20

# ─────────────────────────────────────────────
# XPATHS
# ─────────────────────────────────────────────
XP_USUARIO   = "//input[@type='text' and contains(@class,'v-textfield') and contains(@class,'v-textfield-required')]"
XP_PASS      = "//input[@type='password' and contains(@class,'v-textfield') and contains(@class,'v-textfield-required')]"
XP_BTN_LOGIN = "//div[contains(@class,'v-button-login') and .//span[@class='v-button-caption' and normalize-space()='Ingresar']]"
XP_CUENTA    = "//input[@type='text' and contains(@class,'v-textfield') and @maxlength='8']"
XP_CONSULTAR = "//span[@class='v-button-caption' and normalize-space()='Consultar']"
XP_NUEVO     = "//div[@class='v-captiontext' and normalize-space()='Nuevo (Alt+N)']"
XP_ERROR     = "//div[contains(@class,'v-Notification-error')]"
XP_POPUP     = "//div[contains(@class,'popupContent')]"

# ─────────────────────────────────────────────
# JS: siempre opera sobre el ÚLTIMO elemento
# ─────────────────────────────────────────────
JS_FOCUS_CAMPO = """
    () => {
        const inputs = Array.from(document.querySelectorAll('input[type="text"][maxlength="8"]'));
        if (inputs.length > 0) {
            const el = inputs[inputs.length - 1];
            el.scrollIntoView({ behavior: 'instant', block: 'center' });
            el.focus();
            el.value = '';
            return true;
        }
        return false;
    }
"""

JS_CLICK_CONSULTAR = """
    () => {
        const spans = Array.from(document.querySelectorAll('span.v-button-caption'));
        const btns = spans.filter(s => s.textContent.trim() === 'Consultar');
        if (btns.length > 0) {
            const el = btns[btns.length - 1];
            el.scrollIntoView({ behavior: 'instant', block: 'center' });
            el.click();
            return true;
        }
        return false;
    }
"""

JS_CLICK_NUEVO = """
    () => {
        const divs = Array.from(document.querySelectorAll('div.v-captiontext'));
        const btns = divs.filter(d => d.textContent.trim() === 'Nuevo (Alt+N)');
        if (btns.length > 0) {
            const el = btns[btns.length - 1];
            el.scrollIntoView({ behavior: 'instant', block: 'center' });
            el.click();
            return true;
        }
        return false;
    }
"""

JS_CONTAR_NODOS = """
    () => {
        const tds = Array.from(document.querySelectorAll('td'));
        return tds.filter(td => {
            const b = td.querySelector('b');
            return b && b.textContent.trim() === 'Nodo:';
        }).length;
    }
"""

JS_EXTRAER_ULTIMO_NODO = """
    () => {
        const tds = Array.from(document.querySelectorAll('td'));
        const nodoTds = tds.filter(td => {
            const b = td.querySelector('b');
            return b && b.textContent.trim() === 'Nodo:';
        });
        if (nodoTds.length === 0) return null;
        const ultimo = nodoTds[nodoTds.length - 1];
        return ultimo.textContent.trim().replace(/^Nodo:\s*/i, '').trim() || null;
    }
"""

JS_LEER_CAMPO = """
    () => {
        const inputs = Array.from(document.querySelectorAll('input[type="text"][maxlength="8"]'));
        if (inputs.length > 0) return inputs[inputs.length - 1].value;
        return null;
    }
"""


# ─────────────────────────────────────────────
# HELPERS EXCEL
# ─────────────────────────────────────────────
def cargar_excel(path: str):
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    headers = [str(c.value).strip() if c.value else "" for c in ws[1]]
    try:
        col_cuenta = headers.index("CUENTA") + 1
        col_nodo   = headers.index("nodo_diagnosticador") + 1
    except ValueError as e:
        raise RuntimeError(f"Columna no encontrada en el Excel: {e}")
    cuentas = []
    saltadas = 0
    for row in ws.iter_rows(min_row=2):
        cuenta_val = row[col_cuenta - 1].value
        nodo_val   = row[col_nodo - 1].value
        if cuenta_val is None:
            continue
        # Saltar si ya tiene nodo_diagnosticador con valor
        if nodo_val is not None and str(nodo_val).strip() != "":
            saltadas += 1
            continue
        cuentas.append((row[col_cuenta - 1].row, str(cuenta_val).strip()))
    if saltadas > 0:
        print(f"    (Se saltaron {saltadas} cuentas que ya tienen nodo_diagnosticador)")
    return wb, ws, col_nodo, cuentas


def guardar_nodo(ws, fila: int, col_nodo: int, valor: str):
    ws.cell(row=fila, column=col_nodo, value=valor)


# ─────────────────────────────────────────────
# HELPERS PLAYWRIGHT
# ─────────────────────────────────────────────
async def crear_pagina_fresca(browser):
    """Cierra cualquier contexto anterior y crea uno nuevo limpio."""
    context = await browser.new_context()
    page = await context.new_page()
    return context, page


async def login(browser, max_intentos: int = 3):
    """
    Abre el diagnosticador e inicia sesión.
    En cada reintento cierra el contexto y abre uno nuevo (no recarga).
    Retorna (context, page) si tuvo éxito.
    Lanza RuntimeError si falla los max_intentos.
    """
    context = None
    page = None

    for intento in range(1, max_intentos + 1):
        # Cerrar contexto anterior si existe
        if context is not None:
            try:
                await context.close()
            except Exception:
                pass
            await asyncio.sleep(3)

        print(f"  → Abriendo navegador (intento {intento}/{max_intentos})...")
        context, page = await crear_pagina_fresca(browser)

        try:
            print(f"  → Navegando al diagnosticador...")
            await page.goto(URL, wait_until="networkidle", timeout=30_000)
            await asyncio.sleep(3)

            print("  → Esperando formulario de login...")
            await page.wait_for_selector(f"xpath={XP_USUARIO}", timeout=15_000)
            await asyncio.sleep(1)

            print("  → Ingresando credenciales...")
            await page.fill(f"xpath={XP_USUARIO}", USUARIO)
            await asyncio.sleep(1)
            await page.fill(f"xpath={XP_PASS}", CONTRASENA)
            await asyncio.sleep(1)
            await page.click(f"xpath={XP_BTN_LOGIN}")
            await asyncio.sleep(3)

            # Verificar que entró (campo de cuenta visible)
            await page.wait_for_selector(f"xpath={XP_CUENTA}", timeout=15_000)
            await asyncio.sleep(2)
            print("  → Login exitoso.")
            return context, page  # ← éxito

        except PlaywrightTimeout:
            print(f"  ⚠ Intento {intento} fallido (página no respondió).")
            if intento < max_intentos:
                print(f"  → Cerrando y reabriendo en 5 segundos...")
                await asyncio.sleep(5)
            else:
                try:
                    await context.close()
                except Exception:
                    pass
                raise RuntimeError(
                    f"No se pudo iniciar sesión después de {max_intentos} intentos."
                )


async def hay_error(page) -> bool:
    try:
        await page.wait_for_selector(f"xpath={XP_ERROR}", timeout=4_000)
        return True
    except PlaywrightTimeout:
        return False


async def hay_popup(page) -> bool:
    try:
        await page.wait_for_selector(f"xpath={XP_POPUP}", state="visible", timeout=3_000)
        return True
    except PlaywrightTimeout:
        return False


async def cerrar_popup(page):
    await page.keyboard.press("Escape")
    await asyncio.sleep(2)
    print("  ✓ Popup cerrado con Escape.")


async def consultar_cuenta(page, cuenta: str) -> str:
    print(f"  → Ingresando cuenta: {cuenta}")

    nodos_antes = await page.evaluate(JS_CONTAR_NODOS)
    print(f"  → Nodos en DOM antes: {nodos_antes}")

    # Esperar campo
    await page.wait_for_selector(f"xpath={XP_CUENTA}", timeout=ESPERA_PAGINA * 1000)
    await asyncio.sleep(2)

    # 1) Scroll + focus en el campo vía JS
    await page.evaluate(JS_FOCUS_CAMPO)
    await asyncio.sleep(1)

    # 2) Escribir la cuenta tecla por tecla (el campo ya tiene focus)
    await page.keyboard.press("Control+a")
    await asyncio.sleep(0.3)
    await page.keyboard.type(cuenta, delay=120)
    await asyncio.sleep(1)

    # 3) Presionar Tab para salir del campo → Vaadin reconoce el valor
    await page.keyboard.press("Tab")
    await asyncio.sleep(1)

    # Verificar que el valor quedó en el campo
    valor_en_campo = await page.evaluate(JS_LEER_CAMPO)
    print(f"  → Valor en campo después de Tab: '{valor_en_campo}'")

    # ── Primer Consultar ──────────────────────────────────
    print("  → Primer Consultar...")
    await page.evaluate(JS_CLICK_CONSULTAR)
    await asyncio.sleep(5)

    # Si hay popup → cerrar y saltar esta cuenta
    if await hay_popup(page):
        print("  ⚠ Popup detectado, saltando cuenta.")
        await cerrar_popup(page)
        return "NO ENCONTRADO"

    if await hay_error(page):
        print("  ✗ Error tras primer Consultar.")
        return "NO ENCONTRADO"

    # Verificar si el nodo ya apareció con el primer Consultar
    nodos_tras_primero = await page.evaluate(JS_CONTAR_NODOS)
    if nodos_tras_primero > nodos_antes:
        print("  → Nodo apareció tras primer Consultar, sin necesidad de segundo.")
    else:
        # No hay nodo aún: esperar si aparece un segundo Consultar
        segundo_consultar = False
        try:
            await page.wait_for_selector(
                f"xpath={XP_CONSULTAR}", state="visible",
                timeout=ESPERA_PAGINA * 1000
            )
            await asyncio.sleep(4)
            segundo_consultar = True
        except PlaywrightTimeout:
            pass

        if segundo_consultar:
            # ── Segundo Consultar ─────────────────────────────────
            print("  → Segundo Consultar...")
            await page.evaluate(JS_CLICK_CONSULTAR)
            await asyncio.sleep(5)

            if await hay_error(page):
                print("  ✗ Error tras segundo Consultar.")
                return "NO ENCONTRADO"
        else:
            print("  → No hay segundo Consultar, buscando nodo directamente...")

    # Esperar nuevo nodo en DOM
    print(f"  → Esperando resultado del nodo (hasta {ESPERA_RESULTADO}s)...")
    inicio = asyncio.get_event_loop().time()

    while True:
        if asyncio.get_event_loop().time() - inicio > ESPERA_RESULTADO:
            print("  ✗ Tiempo agotado esperando nodo.")
            return "NO ENCONTRADO"

        if await hay_error(page):
            print("  ✗ Error mientras esperaba el nodo.")
            return "NO ENCONTRADO"

        nodos_ahora = await page.evaluate(JS_CONTAR_NODOS)
        if nodos_ahora > nodos_antes:
            print(f"  → Nuevo nodo detectado ({nodos_antes} → {nodos_ahora})")
            await asyncio.sleep(2)
            break

        await asyncio.sleep(2)

    nodo_valor = await page.evaluate(JS_EXTRAER_ULTIMO_NODO)
    if nodo_valor:
        print(f"  ✓ Nodo encontrado: {nodo_valor}")
        return nodo_valor
    else:
        print("  ✗ No se pudo extraer el nodo.")
        return "NO ENCONTRADO"


async def presionar_nuevo(page):
    try:
        await page.wait_for_selector(f"xpath={XP_NUEVO}", timeout=10_000)
        await asyncio.sleep(1)
        await page.evaluate(JS_CLICK_NUEVO)
        await asyncio.sleep(3)
        print("  → Nuevo presionado, formulario listo.")
    except Exception as e:
        print(f"  ⚠ No se pudo presionar Nuevo: {e}")


# ─────────────────────────────────────────────
# FLUJO PRINCIPAL
# ─────────────────────────────────────────────
async def main():
    print("=" * 55)
    print("  AUTOMATIZACIÓN NODOS DIAGNOSTICADOR")
    print("=" * 55)

    print(f"\n[1] Cargando Excel: {EXCEL_PATH}")
    wb, ws, col_nodo, cuentas = cargar_excel(EXCEL_PATH)
    print(f"    {len(cuentas)} cuentas encontradas.\n")

    async with async_playwright() as pw:
        browser = await pw.chromium.launch(headless=False, slow_mo=300)

        print("[2] Iniciando sesión...")
        try:
            context, page = await login(browser)
        except RuntimeError as e:
            print(f"\n  ❌ {e}")
            print("  💾 Guardando Excel con lo procesado hasta ahora...")
            wb.save(EXCEL_PATH)
            print("  ✅ Excel guardado. Vuelve a correr el script para continuar.")
            await browser.close()
            return

        for idx, (fila, cuenta) in enumerate(cuentas, start=1):
            print(f"\n{'─'*45}")
            print(f"[{idx}/{len(cuentas)}] Cuenta: {cuenta}  (fila Excel: {fila})")
            print(f"{'─'*45}")

            # Reiniciar sesión cada REINICIAR_CADA consultas
            if idx > 1 and (idx - 1) % REINICIAR_CADA == 0:
                print(f"\n  ♻  Reiniciando sesión (cada {REINICIAR_CADA} consultas)...")
                try:
                    await context.close()
                except Exception:
                    pass
                await asyncio.sleep(3)
                try:
                    context, page = await login(browser)
                except RuntimeError as e:
                    print(f"\n  ❌ {e}")
                    print("  💾 Guardando Excel con lo procesado hasta ahora...")
                    wb.save(EXCEL_PATH)
                    print("  ✅ Excel guardado. Vuelve a correr el script para continuar.")
                    await browser.close()
                    return

            nodo = await consultar_cuenta(page, cuenta)

            guardar_nodo(ws, fila, col_nodo, nodo)
            wb.save(EXCEL_PATH)
            print(f"  💾 Guardado '{nodo}' en fila {fila}.")

            if idx < len(cuentas):
                await presionar_nuevo(page)

        await browser.close()

    print("\n" + "=" * 55)
    print("  ✅ PROCESO COMPLETADO")
    print("=" * 55)

    # ─────────────────────────────────────────────
    # ENVIAR EXCEL POR WHATSAPP
    # ─────────────────────────────────────────────
    print("\n📱 Enviando Excel por WhatsApp...")
    # Ruta al sender JS (misma carpeta que este script)
    script_dir = os.path.dirname(os.path.abspath(__file__))
    sender_js = os.path.join(script_dir, "whatsapp_excel_sender.js")

    try:
        resultado_ws = subprocess.run(
            ["node", sender_js, "--excel", EXCEL_PATH],
            check=True
        )
        print("✅ WhatsApp: Excel enviado correctamente.")
    except FileNotFoundError:
        print("⚠️  No se encontró 'node'. Verificá que Node.js esté instalado y en el PATH.")
    except subprocess.CalledProcessError as e:
        print(f"⚠️  El envío por WhatsApp falló (código {e.returncode}). El Excel sí quedó guardado.")


if __name__ == "__main__":
    asyncio.run(main())