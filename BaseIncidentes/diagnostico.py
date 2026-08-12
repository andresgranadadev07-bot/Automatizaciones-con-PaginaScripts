"""
Versión de DIAGNÓSTICO - Muestra todas las líneas y puntos encontrados
"""

import asyncio
import re
from pathlib import Path
from playwright.async_api import async_playwright

REPORT_URL = "https://app.powerbi.com/reportEmbed?reportId=f2af0493-ad8b-4b59-80ee-5dcc0719912c&autoAuth=true&ctid=46bb22b8-4c2c-40ff-8360-7b6334821279"
SCRIPT_DIR = Path(__file__).parent
BROWSER_DATA = SCRIPT_DIR / "browser_data"

XPATH = {
    'bookmark_trf': "//div[@role='button' and contains(@class,'bookmarkNavigator')][.//div[normalize-space()='TRF COMPARACIÓN REG.']]",
}

async def diagnostic_chart(page):
    """Diagnóstico: muestra todas las líneas y sus puntos finales"""
    print("\n" + "="*70)
    print("  DIAGNÓSTICO DEL GRÁFICO")
    print("="*70)
    
    # Esperar a que cargue
    await asyncio.sleep(3)
    
    # Buscar el SVG
    chart = page.locator("svg.lineChartSVG")
    await chart.wait_for(state="visible", timeout=30000)
    box = await chart.bounding_box()
    print(f"\n📐 SVG encontrado: {box['width']:.0f} x {box['height']:.0f} px")
    print(f"   Posición: X={box['x']:.0f}, Y={box['y']:.0f}")
    
    # Buscar TODAS las líneas con diferentes selectores
    print("\n🔍 Buscando líneas...")
    
    # 1. Líneas con class="line"
    lines1 = chart.locator("path.line")
    count1 = await lines1.count()
    print(f"   - path.line: {count1} líneas")
    
    # 2. Líneas de interactividad
    lines2 = chart.locator("path[data-sub-selection-object-name='lines']")
    count2 = await lines2.count()
    print(f"   - path con data-sub-selection-object-name='lines': {count2} líneas")
    
    # 3. Cualquier path con atributo d largo
    all_paths = chart.locator("path[d]")
    count3 = await all_paths.count()
    print(f"   - Todos los path con atributo 'd': {count3}")
    
    # Analizar cada línea
    print("\n📊 Detalle de líneas encontradas:")
    print("-" * 70)
    
    # Probar con path.line primero
    for i in range(count1):
        line = lines1.nth(i)
        d_attr = await line.get_attribute("d")
        if d_attr:
            points = re.findall(r'([ML])\s*([\d.]+)\s*,([\d.]+)', d_attr)
            if points:
                last_cmd, last_x, last_y = points[-1]
                # Calcular posición absoluta
                abs_x = box["x"] + float(last_x)
                abs_y = box["y"] + float(last_y)
                # Obtener color
                style = await line.get_attribute("style") or ""
                color_match = re.search(r'stroke:rgb\(([^)]+)\)', style)
                color = color_match.group(0) if color_match else "sin color"
                print(f"   Línea {i}: último punto ({float(last_x):.2f}, {float(last_y):.2f}) → ")
                print(f"            Absoluto: ({abs_x:.0f}, {abs_y:.0f}) | {color[:30]}")
    
    # Probar con líneas de interactividad
    for i in range(count2):
        line = lines2.nth(i)
        d_attr = await line.get_attribute("d")
        if d_attr:
            points = re.findall(r'([ML])\s*([\d.]+)\s*,([\d.]+)', d_attr)
            if points:
                last_cmd, last_x, last_y = points[-1]
                abs_x = box["x"] + float(last_x)
                abs_y = box["y"] + float(last_y)
                print(f"   Interactividad {i}: último punto ({float(last_x):.2f}, {float(last_y):.2f}) → ")
                print(f"                     Absoluto: ({abs_x:.0f}, {abs_y:.0f})")
    
    print("\n" + "="*70)
    print("  💡 ¿Cuál de estas líneas es la que quieres?")
    print("  La que tiene los porcentajes que quieres capturar.")
    print("="*70)
    
    # Mover el mouse al último punto de la última línea para probar
    if count2 > 0:
        print("\n🖱️  Probando: mover mouse al último punto de la última línea de interactividad...")
        last_line = lines2.nth(-1)
        d_attr = await last_line.get_attribute("d")
        points = re.findall(r'([ML])\s*([\d.]+)\s*,([\d.]+)', d_attr)
        if points:
            last_cmd, last_x, last_y = points[-1]
            target_x = box["x"] + float(last_x)
            target_y = box["y"] + float(last_y)
            print(f"   Moviendo a: ({target_x:.0f}, {target_y:.0f})")
            
            # Movimiento suave
            await page.mouse.move(target_x, target_y, steps=20)
            await asyncio.sleep(2)
            
            # Tomar captura de prueba
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filepath = SCRIPT_DIR / f"diagnostico_{timestamp}.png"
            await page.screenshot(path=str(filepath))
            print(f"\n📸 Captura de diagnóstico guardada: {filepath}")
            print("   Revisa si apareció el tooltip que quieres.")

async def main():
    async with async_playwright() as p:
        context = await p.chromium.launch_persistent_context(
            user_data_dir=str(BROWSER_DATA),
            headless=False,
            args=["--start-maximized"],
        )
        page = await context.new_page()
        
        print("🌐 Navegando al reporte...")
        await page.goto(REPORT_URL, wait_until="domcontentloaded", timeout=60000)
        await asyncio.sleep(5)
        
        # Click en bookmark
        elem = page.locator(f'xpath={XPATH["bookmark_trf"]}')
        await elem.click()
        await asyncio.sleep(5)
        
        # Ejecutar diagnóstico
        await diagnostic_chart(page)
        
        input("\n📌 Presiona ENTER para cerrar...")
        await context.close()

if __name__ == "__main__":
    from datetime import datetime
    asyncio.run(main())