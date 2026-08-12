"""
Automatización Power BI → Captura de Tooltip con COORDENADAS EXACTAS
Coordenadas REALES: X=1455, Y=297
"""

import asyncio
from datetime import datetime
from pathlib import Path
from playwright.async_api import async_playwright

# ─────────────────────────────────────────────
# CONFIGURACIÓN
# ─────────────────────────────────────────────
REPORT_URL = "https://app.powerbi.com/reportEmbed?reportId=f2af0493-ad8b-4b59-80ee-5dcc0719912c&autoAuth=true&ctid=46bb22b8-4c2c-40ff-8360-7b6334821279"

SCRIPT_DIR = Path(__file__).parent
BROWSER_DATA = SCRIPT_DIR / "browser_data"
CAPTURAS_DIR = SCRIPT_DIR / "capturas"

# ═══════════════════════════════════════════════════
# 📍 COORDENADAS REALES (TÚ LAS PROPORCIONASTE)
# ═══════════════════════════════════════════════════
COORDENADAS = {
    'x': 1455,  # ← Coordenada real X
    'y': 297,   # ← Coordenada real Y
}
# ═══════════════════════════════════════════════════

XPATH = {
    'bookmark_trf': "//div[@role='button' and contains(@class,'bookmarkNavigator')][.//div[normalize-space()='TRF COMPARACIÓN REG.']]",
}

# ─────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────
async def wait_for_report(page, extra_seconds: float = 2.0):
    await asyncio.sleep(extra_seconds)
    try:
        await page.wait_for_load_state("networkidle", timeout=15000)
    except Exception:
        pass

async def robust_click(page, xpath: str, label: str = "", timeout: int = 15000):
    try:
        elem = page.locator(f'xpath={xpath}')
        await elem.wait_for(state="visible", timeout=timeout)
        try:
            await elem.click(timeout=5000)
        except Exception:
            await elem.scroll_into_view_if_needed(timeout=5000)
            await asyncio.sleep(0.3)
            try:
                await elem.evaluate("el => el.click()")
            except Exception:
                await elem.dispatch_event("click")
        await asyncio.sleep(1.0)
        print(f"  ✅ Click: {label or xpath[:60]}")
        return True
    except Exception as e:
        print(f"  ❌ Error click {label or xpath[:60]}: {e}")
        return False

async def ensure_logged_in(page):
    for _ in range(10):
        await asyncio.sleep(1)
        current_url = page.url
        if "login" in current_url.lower() or "microsoftonline" in current_url.lower():
            break
        if "powerbi" in current_url.lower():
            break

    current_url = page.url
    if "login" in current_url.lower() or "microsoftonline" in current_url.lower():
        print("\n⚠️  Se requiere login manual.")
        print("    1. Inicia sesión con tu cuenta Microsoft")
        print("    2. Espera a que el reporte cargue")
        print("    3. Presiona ENTER aquí cuando el reporte esté listo")
        input("\n    >>> Presiona ENTER: ")
        print("  💾 Sesión guardada automáticamente en browser_data/")
    else:
        print("  ✅ Login automático exitoso")

# ─────────────────────────────────────────────
# FUNCIÓN PARA ESPERAR TOOLTIP CON MÚLTIPLES SELECTORES
# ─────────────────────────────────────────────
async def wait_for_tooltip_advanced(page, timeout: int = 10000):
    """
    Espera el tooltip usando múltiples estrategias
    """
    print("  ⏳ Buscando tooltip (cuadro blanco)...")
    
    # Estrategia 1: Selectores comunes de Power BI
    selectors = [
        "div[class*='tooltip']",
        ".tooltip-container",
        ".powerbi-tooltip",
        ".visual-tooltip",
        "g.label-container",
        ".label-container-background",
        "[class*='popup']",
        "[class*='hover']",
    ]
    
    for selector in selectors:
        try:
            elements = page.locator(selector)
            count = await elements.count()
            for i in range(count):
                element = elements.nth(i)
                if await element.is_visible():
                    text = await element.text_content()
                    if text and any(c.isdigit() for c in text) and '%' in text:
                        style = await element.get_attribute("style") or ""
                        # Verificar que sea un tooltip (no label fijo)
                        if "fill-opacity" not in style or "fill-opacity: 0.5" not in style:
                            print(f"  ✅ Tooltip encontrado: '{text.strip()[:50]}...'")
                            return element
        except:
            continue
    
    # Estrategia 2: Buscar cualquier elemento que aparezca después del hover
    try:
        # Buscar cambios en el DOM
        elements = page.locator("*")
        count = await elements.count()
        for i in range(count):
            element = elements.nth(i)
            if await element.is_visible():
                text = await element.text_content()
                if text and any(c.isdigit() for c in text) and '%' in text:
                    # Verificar que sea un elemento que no estaba visible antes
                    style = await element.get_attribute("style") or ""
                    if "display: none" not in style and "opacity: 0" not in style:
                        print(f"  ✅ Posible tooltip encontrado: '{text.strip()[:50]}...'")
                        return element
    except:
        pass
    
    print("  ❌ No se encontró tooltip")
    return None

# ─────────────────────────────────────────────
# FUNCIÓN PARA ESPERAR LÍNEA DE HOVER
# ─────────────────────────────────────────────
async def wait_for_hover_line(page, timeout: int = 5000):
    """
    Espera a que aparezca la línea vertical de hover
    """
    print("  ⏳ Buscando línea de hover...")
    
    try:
        # Buscar el hoverLineGroup
        hover_line = page.locator("g.hoverLineGroup line")
        
        # Esperar a que sea visible (opacity != 0)
        for i in range(timeout // 500):
            style = await hover_line.get_attribute("style")
            if style and "opacity: 0" not in style:
                print("  ✅ Línea de hover visible")
                return True
            await asyncio.sleep(0.5)
        
        print("  ⚠️  No se detectó línea de hover")
        return False
    except:
        print("  ⚠️  No se encontró hoverLineGroup")
        return False

# ─────────────────────────────────────────────
# FUNCIÓN PARA HOVER CON MÚLTIPLES INTENTOS
# ─────────────────────────────────────────────
async def perform_hover_with_retry(page, x, y):
    """
    Realiza el hover con múltiples estrategias
    """
    print(f"\n🖱️  Posicionando mouse en ({x}, {y})...")
    
    # Estrategia 1: Movimiento suave directo
    await page.mouse.move(x, y, steps=30)
    await asyncio.sleep(0.5)
    
    # Estrategia 2: Pequeño movimiento circular para activar
    offsets = [(0, 0), (2, 0), (0, 2), (-2, 0), (0, -2), (0, 0)]
    for dx, dy in offsets:
        await page.mouse.move(x + dx, y + dy, steps=5)
        await asyncio.sleep(0.1)
    
    await asyncio.sleep(0.5)
    
    # Estrategia 3: Hover y mantener
    await page.mouse.move(x, y, steps=10)
    await asyncio.sleep(1.0)
    
    # Estrategia 4: Disparar evento JavaScript como respaldo
    await page.evaluate(f"""
        () => {{
            const event = new MouseEvent('mousemove', {{
                clientX: {x},
                clientY: {y},
                bubbles: true,
                cancelable: true
            }});
            document.elementFromPoint({x}, {y})?.dispatchEvent(event);
        }}
    """)
    
    await asyncio.sleep(0.5)
    print("  ✅ Hover completado")

# ─────────────────────────────────────────────
# TOMAR CAPTURA
# ─────────────────────────────────────────────
async def take_screenshot(page, filename: str = None):
    """Toma captura de la pantalla"""
    CAPTURAS_DIR.mkdir(exist_ok=True)
    
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    
    if filename is None:
        filename = f"TRF_Tooltip_{timestamp}.png"
    
    filepath = CAPTURAS_DIR / filename
    await page.screenshot(path=str(filepath), full_page=True)
    print(f"\n📸 Captura guardada: {filepath}")
    
    # Guardar también con un zoom al área del tooltip
    try:
        # Capturar la zona donde debería estar el tooltip (centro de la pantalla)
        viewport = page.viewport_size
        if viewport:
            # Área alrededor de las coordenadas
            clip = {
                'x': COORDENADAS['x'] - 200,
                'y': COORDENADAS['y'] - 150,
                'width': 400,
                'height': 300
            }
            zoom_path = CAPTURAS_DIR / f"tooltip_zoom_{timestamp}.png"
            await page.screenshot(path=str(zoom_path), clip=clip)
            print(f"🔍 Zoom del tooltip: {zoom_path}")
    except:
        pass
    
    return filepath

# ─────────────────────────────────────────────
# FUNCIÓN PRINCIPAL
# ─────────────────────────────────────────────
async def capture_with_coordinates(page):
    """
    Captura usando las coordenadas exactas
    """
    print("\n" + "="*70)
    print("  CAPTURA CON COORDENADAS EXACTAS")
    print("="*70)
    
    print(f"\n📍 Coordenadas: ({COORDENADAS['x']}, {COORDENADAS['y']})")
    
    # ── 1) Click bookmark ────────────────────────────────────────────
    print("\n🔖 Aplicando bookmark: TRF COMPARACIÓN REG.")
    await robust_click(page, XPATH['bookmark_trf'], "Bookmark TRF COMPARACIÓN REG.")
    await wait_for_report(page, extra_seconds=3.0)
    
    # ── 2) Realizar hover ─────────────────────────────────────────────
    await perform_hover_with_retry(page, COORDENADAS['x'], COORDENADAS['y'])
    
    # ── 3) Esperar línea de hover ────────────────────────────────────
    hover_ok = await wait_for_hover_line(page)
    
    # ── 4) Esperar tooltip ────────────────────────────────────────────
    tooltip = await wait_for_tooltip_advanced(page)
    
    # ── 5) Si no hay tooltip, intentar con JavaScript ────────────────
    if not tooltip:
        print("\n  🔄 Intentando activar tooltip con JavaScript...")
        await page.evaluate(f"""
            () => {{
                // Buscar el punto y disparar eventos
                const elements = document.elementsFromPoint({COORDENADAS['x']}, {COORDENADAS['y']});
                elements.forEach(el => {{
                    el.dispatchEvent(new MouseEvent('mouseenter', {{ bubbles: true }}));
                    el.dispatchEvent(new MouseEvent('mousemove', {{ 
                        clientX: {COORDENADAS['x']}, 
                        clientY: {COORDENADAS['y']},
                        bubbles: true 
                    }}));
                    el.dispatchEvent(new MouseEvent('mouseover', {{ bubbles: true }}));
                }});
            }}
        """)
        await asyncio.sleep(1)
        tooltip = await wait_for_tooltip_advanced(page)
    
    # ── 6) Tomar captura ─────────────────────────────────────────────
    await asyncio.sleep(0.5)
    filepath = await take_screenshot(page)
    
    # ── 7) Resumen ────────────────────────────────────────────────────
    print("\n" + "="*70)
    print("  ✅ CAPTURA COMPLETADA")
    print("="*70)
    print(f"  📍 Coordenadas: ({COORDENADAS['x']}, {COORDENADAS['y']})")
    print(f"  📏 Línea hover: {'✅ Sí' if hover_ok else '❌ No'}")
    print(f"  💬 Tooltip: {'✅ Sí' if tooltip else '❌ No'}")
    print(f"  📸 Archivo: {filepath}")
    
    if not tooltip:
        print("\n  ⚠️  El tooltip no fue detectado automáticamente.")
        print("  Pero la captura se tomó igual. Revisa la imagen.")
    
    return filepath

# ─────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────
async def main():
    print("="*70)
    print("  AUTOMATIZACIÓN POWER BI → Captura Tooltip")
    print(f"  Coordenadas: X={COORDENADAS['x']}, Y={COORDENADAS['y']}")
    print("="*70)
    
    BROWSER_DATA.mkdir(exist_ok=True)
    CAPTURAS_DIR.mkdir(exist_ok=True)
    
    async with async_playwright() as p:
        context = await p.chromium.launch_persistent_context(
            user_data_dir=str(BROWSER_DATA),
            headless=False,
            accept_downloads=True,
            args=["--start-maximized"],
            viewport=None,
        )
        page = await context.new_page()
        
        print("\n🌐 Navegando al reporte...")
        await page.goto(REPORT_URL, wait_until="domcontentloaded", timeout=60000)
        await ensure_logged_in(page)
        await wait_for_report(page)
        print("  ✅ Reporte cargado")
        
        # Ejecutar captura
        await capture_with_coordinates(page)
        
        print("\n⏳ Presiona CTRL+C para cerrar o espera 10 segundos...")
        await asyncio.sleep(10)
        await context.close()

if __name__ == "__main__":
    asyncio.run(main())