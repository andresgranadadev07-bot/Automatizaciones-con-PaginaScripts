"""
Automatización Power BI → Excel
Claro - Seguimiento BackLog OTs Fija
"""

import asyncio
import json
import re
import os
import sys
import builtins

# Forzar stdout/stderr a UTF-8 para que los emojis y caracteres especiales
# no fallen en consolas Windows con cp1252
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

# Forzar flush en cada print para que los logs aparezcan en tiempo real
# en el dashboard (sin esto Python bufferiza y los manda al final)
_print_original = builtins.print
def print(*args, **kwargs):
    kwargs.setdefault("flush", True)
    _print_original(*args, **kwargs)

from datetime import date, datetime, timedelta
from pathlib import Path
from playwright.async_api import async_playwright
import openpyxl

# ─────────────────────────────────────────────
# CONFIGURACIÓN
# ─────────────────────────────────────────────
REPORT_URL = "https://app.powerbi.com/reportEmbed?reportId=642bb3ec-0ed4-47b7-bb3d-1b129fa4e3e0&autoAuth=true&ctid=46bb22b8-4c2c-40ff-8360-7b6334821279"
EXCEL_PATH = r"D:\OneDrive - Comunicacion Celular S.A.- Comcel S.A\Escritorio\afectacion y desempeño\Seguimiento_de_Reporting_Afectación_y_Desempeño_2025 - copia.xlsx"

# ─────────────────────────────────────────────
# FECHA OBJETIVO
# ─────────────────────────────────────────────
def get_target_dates() -> list[date]:
    """
    Retorna fechas a procesar (siempre el dia anterior, nunca hoy).
    - Lunes: [viernes, sabado, domingo]
    - Otro dia: [ayer]
    Si hubo festivo, ejecuta el script desde el panel ese dia.
    """
    today = date.today()
    if today.weekday() == 0:  # Lunes
        return [
            today - timedelta(days=3),  # viernes
            today - timedelta(days=2),  # sabado
            today - timedelta(days=1),  # domingo
        ]
    return [today - timedelta(days=1)]  # ayer


def get_day_offsets() -> list[int]:
    """Offsets del grafico para get_target_dates(). Lunes->[3,2,1], otro->[1]."""
    today = date.today()
    if today.weekday() == 0:
        return [3, 2, 1]
    return [1]

# ─────────────────────────────────────────────
# EXCEL
# ─────────────────────────────────────────────
def find_date_row(sheet, target_date: date, max_col: int = 20, start_row: int = 1) -> int | None:
    """Busca la fila donde la celda de fecha coincide con target_date."""
    from openpyxl.utils.datetime import from_excel

    def _normalize_excel_date(val):
        if val is None:
            return None
        if isinstance(val, date) and not isinstance(val, datetime):
            return val
        if isinstance(val, datetime):
            return val.date()
        if isinstance(val, str):
            text = val.strip()
            for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%d.%m.%Y", "%m/%d/%Y"):
                try:
                    return datetime.strptime(text, fmt).date()
                except ValueError:
                    continue
            return None
        if isinstance(val, (int, float)):
            try:
                result = from_excel(val)
                return result.date() if isinstance(result, datetime) else result
            except Exception:
                return None
        return None

    for row in sheet.iter_rows(min_row=start_row, max_row=sheet.max_row, min_col=1, max_col=max_col):
        for cell in row:
            normalized = _normalize_excel_date(cell.value)
            if normalized == target_date:
                return cell.row
    return None


def find_col_by_header(sheet, header_name: str, header_row: int = None) -> int | None:
    """Busca el índice de columna por nombre de encabezado."""
    search_rows = range(1, 10) if header_row is None else [header_row]
    for r in search_rows:
        for cell in sheet[r]:
            if cell.value and str(cell.value).strip().upper() == header_name.strip().upper():
                return cell.column
    return None

# write_to_excel() eliminada — se usa write_to_excel_advanced() que maneja
# correctamente las fechas pasadas por parámetro desde all_data.

# ─────────────────────────────────────────────
# PLAYWRIGHT - UTILIDADES
# ─────────────────────────────────────────────
async def close_dropdowns(page):
    """Cierra cualquier desplegable abierto haciendo click en zona neutra del reporte."""
    await page.keyboard.press("Escape")
    await asyncio.sleep(0.3)
    # Click en zona neutra del report canvas (esquina superior izquierda)
    try:
        await page.click('div[class*="reportPage"]', position={"x": 10, "y": 10}, timeout=3000)
    except Exception:
        pass
    await asyncio.sleep(0.5)


async def close_dropdown(page, dropdown_xpath: str, label: str = ""):
    """
    Cierra un desplegable haciendo click de nuevo en su botón chevron.
    Usa JS click para evitar que visualHeaderItemContainer intercepte.
    """
    try:
        btn = page.locator(f'xpath={dropdown_xpath}')
        await btn.wait_for(state="visible", timeout=5000)
        try:
            await btn.click(timeout=3000)
        except Exception:
            await btn.scroll_into_view_if_needed(timeout=3000)
            await asyncio.sleep(0.2)
            await btn.evaluate("el => el.click()")
        await asyncio.sleep(0.5)
        print(f"  🔒 Cerrado dropdown: {label or dropdown_xpath[:50]}")
    except Exception:
        await close_dropdowns(page)

async def wait_for_report(page):
    """Espera a que el reporte cargue completamente."""
    await close_dropdowns(page)
    try:
        await page.wait_for_selector(
            'rect[data-automation-type="column-chart-rect"]',
            state="visible",
            timeout=30000
        )
    except Exception:
        await asyncio.sleep(3)
    await asyncio.sleep(2)

async def click_slicer(page, xpath: str, label: str = ""):
    """
    Hace click en un elemento por xpath.
    Si el click normal falla por elemento superpuesto (Power BI visual headers),
    usa scroll_into_view + JavaScript click como fallback.
    """
    try:
        elem = page.locator(f'xpath={xpath}')
        await elem.wait_for(state="visible", timeout=15000)
        try:
            # Intento 1: click normal
            await elem.click(timeout=5000)
        except Exception:
            # Intento 2: scroll + JS click (evita que visualHeaderItemContainer intercepte)
            await elem.scroll_into_view_if_needed(timeout=5000)
            await asyncio.sleep(0.3)
            await elem.evaluate("el => el.click()")
        await asyncio.sleep(1.5)
        print(f"  ✅ Click: {label or xpath[:60]}")
    except Exception as e:
        print(f"  ❌ Error click {label}: {e}")

async def set_checkbox_state(page, xpath: str, checked: bool, label: str = "") -> bool:
    """Selecciona o deselecciona un checkbox dentro de un slicer según el estado deseado."""
    try:
        elem = page.locator(f'xpath={xpath}')
        await elem.wait_for(state="visible", timeout=5000)
        current = await elem.evaluate(
            "el => el.classList.contains('checked') || el.getAttribute('aria-checked') === 'true'"
        )
        if current == checked:
            return True
        try:
            await elem.click(timeout=5000)
        except Exception:
            await elem.scroll_into_view_if_needed(timeout=5000)
            await asyncio.sleep(0.2)
            await elem.evaluate("el => el.click()")
        await asyncio.sleep(0.5)
        action = "Select" if checked else "Deselect"
        print(f"  ✅ {action} {label or xpath[:40]}")
        return True
    except Exception as e:
        print(f"  ❌ Error setting checkbox {label or xpath[:40]}: {e}")
        return False

async def extract_chart_values(page, day_offset: int = 0) -> dict:
    """
    Extrae los 3 valores del gráfico para un día específico.
    day_offset=0 → último día del gráfico, 1 → penúltimo, 2 → antepenúltimo

    Colores esperados por Power BI:
      - Azul   (~rgb(31,119,180) o similar): barra de backlog anterior
      - Naranja (rgb(237,125,49)):           nuevos
      - Gris    (rgb(165,165,165)):          cerrados

    Bola amarilla (backlog del día) = azul + naranja - gris
    IMPORTANTE: Llamar esta función con el desplegable ya cerrado.
    """
    await asyncio.sleep(2)  # Esperar que el gráfico se estabilice

    bars = await page.evaluate(f"""
        () => {{
            const rects = [...document.querySelectorAll('rect[data-automation-type="column-chart-rect"]')];
            if (rects.length === 0) return [];
            const total = parseInt(rects[0]?.getAttribute('aria-setsize') || String(rects.length));
            const offset = {day_offset};
            // Cada día tiene 3 barras; el último grupo termina en posinset=total
            const groupEnd   = total - (offset * 3);
            const groupStart = groupEnd - 2;
            const dayBars = rects.filter(r => {{
                const p = parseInt(r.getAttribute('aria-posinset'));
                return p >= groupStart && p <= groupEnd;
            }});
            return dayBars.map(r => ({{
                posinset: parseInt(r.getAttribute('aria-posinset')),
                label:    r.getAttribute('aria-label') || '0',
                fill:     window.getComputedStyle(r).fill,
            }}));
        }}
    """)

    azul    = None
    naranja = None
    gris    = None

    for bar in bars:
        fill  = bar['fill']   # e.g. "rgb(31, 119, 180)" o "rgb(237, 125, 49)"
        valor = int(float(bar['label'])) if bar['label'] else 0

        # ── Naranja: rgb(237, 125, 49) ──────────────────────────────────
        if '237' in fill and '125' in fill:
            naranja = valor

        # ── Gris: rgb(165, 165, 165) ─────────────────────────────────────
        elif fill.count('165') >= 2:
            gris = valor

        # ── Azul: todo lo que no sea naranja ni gris
        #    Power BI usa aprox rgb(31,119,180) / rgb(70,130,180) / rgb(0,114,189)
        #    — capturamos por exclusión para ser robustos ante variaciones de tema
        else:
            azul = valor

    # Fallback por posición de posinset si los colores no matchearon
    if azul is None and naranja is None and gris is None and len(bars) >= 3:
        sorted_bars = sorted(bars, key=lambda b: b['posinset'])
        # Orden: azul (menor posinset) → naranja → gris
        azul    = int(float(sorted_bars[0]['label'])) if sorted_bars[0]['label'] else 0
        naranja = int(float(sorted_bars[1]['label'])) if sorted_bars[1]['label'] else 0
        gris    = int(float(sorted_bars[2]['label'])) if sorted_bars[2]['label'] else 0
    elif azul is None or naranja is None or gris is None:
        # Rellenar los que falten con 0
        azul    = azul    if azul    is not None else 0
        naranja = naranja if naranja is not None else 0
        gris    = gris    if gris    is not None else 0

    # ── Bola amarilla = azul + naranja - gris ──────────────────────────
    amarillo = max(0, azul + naranja - gris)

    print(f"  🔵 Azul: {azul} | 🟠 Naranja: {naranja} | ⬜ Gris: {gris}")
    print(f"  🟡 Amarillo (Back) = {azul} + {naranja} - {gris} = {amarillo}")
    if len(bars) != 3:
        print(f"  ⚠️  Se encontraron {len(bars)} barras (esperadas 3) — ¿desplegable abierto?")
    return {'amarillo': amarillo, 'naranja': naranja, 'gris': gris}

# ─────────────────────────────────────────────
# PLAYWRIGHT - FILTROS
# ─────────────────────────────────────────────
XPATH = {
    # Regional
    'regional_dropdown':    "//div[@data-testid='visual-style']//h3[normalize-space()='Reg, Dep, Zone Owner']/ancestor::div[contains(@class,'slicer-container')]//i[contains(@class,'chevron-down')]",
    'r3_occidente':         "//div[contains(@class,'slicerItemContainer') and @title='R3 Occidente']//span[contains(@class,'checkbox')]",

    # Aliado
    'aliado_dropdown':      "//div[@data-testid='visual-style'][.//h3[normalize-space()='Aliado']]//i[contains(@class,'chevron-down')]",
    'conectar':             "//div[contains(@class,'slicerItemContainer')][.//span[normalize-space()='CONECTAR']]//span[contains(@class,'checkbox')]",
    'cicsa':                "//span[normalize-space()='CICSA']/ancestor::div[contains(@class,'slicerItemContainer')]//span[contains(@class,'checkbox')]",

    # Grupo/Clasificación
    'grupo_dropdown':       "//div[@data-testid='visual-style'][.//h3[normalize-space()='Grupo, Clasificacion']]//i[contains(@class,'chevron-down')]",
    'afectacion_check':     "//div[contains(@class,'slicerItemContainer') and .//span[normalize-space()='Afectacion']]//span[contains(@class,'checkbox')]",
    'afectacion_expand':    "//div[contains(@class,'slicerItemContainer') and .//span[normalize-space()='Afectacion']]//i[contains(@class,'chevrondownsmall')]",
    'corporativo':          "//span[normalize-space()='Corporativo']/ancestor::div[contains(@class,'slicerItemContainer')]//span[contains(@class,'checkbox')]",
    'masivo':               "//span[normalize-space()='Masivo']/ancestor::div[contains(@class,'slicerItemContainer')]//span[contains(@class,'checkbox')]",
    'troncales':            "//span[normalize-space()='Troncales']/ancestor::div[contains(@class,'slicerItemContainer')]//span[contains(@class,'checkbox')]",
    'desempeño_check':      "//span[normalize-space()='Desempeño']/ancestor::div[contains(@class,'slicerItemContainer')]//span[contains(@class,'checkbox')]",
    'desempeño_expand':     "//span[normalize-space()='Desempeño']/ancestor::div[contains(@class,'slicerItemContainer')]//div[contains(@class,'expandButton')]//i",
    'degradacion':          "//span[normalize-space()='Degradacion']/ancestor::div[contains(@class,'slicerItemContainer')]//span[contains(@class,'checkbox')]",
    'reclamaciones':        "//span[normalize-space()='Reclamaciones']/ancestor::div[contains(@class,'slicerItemContainer')]//span[contains(@class,'checkbox')]",

    # Limpiar todos (Select all / Deselect all toggle — encabezado del slicer)
    # Si Power BI tiene botón "Seleccionar todo", usarlo; si no, deseleccionar uno a uno
    'grupo_select_all':     "//div[@data-testid='visual-style'][.//h3[normalize-space()='Grupo, Clasificacion']]//span[contains(@class,'selectAllTextSpan')]",
}

async def limpiar_grupo_clasificacion(page):
    """
    Limpia todos los checkboxes del slicer Grupo/Clasificación.
    Estrategia: abrir → click 'Seleccionar todo' dos veces (toggle off/on → queda vacío)
    o deseleccionar cada ítem conocido si no hay botón de select-all.
    Deja el slicer cerrado al terminar.
    """
    print("\n🧹 Limpiando slicer Grupo/Clasificación...")
    await click_slicer(page, XPATH['grupo_dropdown'], "Abrir Grupo dropdown")
    await asyncio.sleep(0.5)

    # Intentar con el botón "Seleccionar todo" del slicer
    try:
        sel_all = page.locator(f'xpath={XPATH["grupo_select_all"]}')
        visible = await sel_all.is_visible(timeout=3000)
        if visible:
            # Primer click: deselecciona todo
            await sel_all.click()
            await asyncio.sleep(0.5)
            print("  ✅ Todos los ítems deseleccionados (Select All toggle)")
            await close_dropdown(page, XPATH['grupo_dropdown'], "Grupo dropdown")
            return
    except Exception:
        pass

    # Fallback: deseleccionar manualmente cada ítem conocido que esté marcado
    items_to_clear = [
        XPATH['afectacion_check'],
        XPATH['corporativo'],
        XPATH['masivo'],
        XPATH['troncales'],
        XPATH['desempeño_check'],
        XPATH['degradacion'],
        XPATH['reclamaciones'],
    ]
    for xp in items_to_clear:
        try:
            elem = page.locator(f'xpath={xp}')
            if await elem.is_visible(timeout=1500):
                # Verificar si tiene clase 'checked' antes de clickear
                checked = await elem.evaluate(
                    "el => el.classList.contains('checked') || el.getAttribute('aria-checked') === 'true'"
                )
                if checked:
                    await elem.click()
                    await asyncio.sleep(0.4)
        except Exception:
            pass

    await close_dropdown(page, XPATH['grupo_dropdown'], "Grupo dropdown")
    print("  ✅ Limpieza manual completada")

async def apply_base_filters(page):
    """Aplica filtros base: R3 Occidente y cierra el desplegable."""
    print("\n🔧 Aplicando filtro Regional: R3 Occidente")
    await click_slicer(page, XPATH['regional_dropdown'], "Abrir Regional dropdown")
    await click_slicer(page, XPATH['r3_occidente'], "Seleccionar R3 Occidente")
    # Cerrar el desplegable regional
    await close_dropdown(page, XPATH['regional_dropdown'], "Regional dropdown")
    await wait_for_report(page)

async def select_aliado(page, aliado: str):
    """Selecciona el aliado (CONECTAR o CICSA) y cierra el desplegable."""
    print(f"\n🔧 Seleccionando aliado: {aliado}")
    await click_slicer(page, XPATH['aliado_dropdown'], "Abrir Aliado dropdown")
    xpath_key = 'conectar' if aliado == 'CONECTAR' else 'cicsa'
    await click_slicer(page, XPATH[xpath_key], aliado)
    # Cerrar el desplegable de aliado
    await close_dropdown(page, XPATH['aliado_dropdown'], "Aliado dropdown")
    await wait_for_report(page)

# ─────────────────────────────────────────────
# PROCESOS DE FILTROS POR ALIADO (SEPARADOS)
# ─────────────────────────────────────────────
async def process_conectar_filters(page, day_offset: int = 0) -> dict:
    """
    Procesa filtros para CONECTAR.
    Mismo flujo de Afectación y Desempeño.
    ALIADO: CONECTAR
    """
    result = {}
    print(f"\n📊 === ALIADO: CONECTAR - TABLAS AFECTACIÓN Y DESEMPEÑO (día -{day_offset}) ===")

    # ── [1/4] Afectacion → Back Total (sin abrir slicer, por defecto)
    print("\n  [1/4] Afectacion → Back Total")
    await wait_for_report(page)
    vals = await extract_chart_values(page, day_offset)
    result['Back Total'] = vals['amarillo']
    result['Nuevos_1']   = vals['naranja']
    result['Cerrado_1']  = vals['gris']

    # ── [2/4] Corporativo → Back E&N
    print("\n  [2/4] Corporativo → Back E&N")    
    await click_slicer(page, XPATH['grupo_dropdown'],    "Abrir Grupo dropdown")    
    await set_checkbox_state(page, XPATH['afectacion_check'], True, "Deselect Afectacion")
    await click_slicer(page, XPATH['afectacion_expand'], "Expand subgrupos Afectacion")
    await set_checkbox_state(page, XPATH['corporativo'], True, "Select Corporativo")
    await close_dropdown(page, XPATH['grupo_dropdown'], "Grupo dropdown")
    await wait_for_report(page)
    vals = await extract_chart_values(page, day_offset)
    result['Back E&N']  = vals['amarillo']
    result['Nuevos_2']  = vals['naranja']
    result['Cerrado_2'] = vals['gris']

    # ── [3/4] Masivo → Back Masivo
    print("\n  [3/4] Masivo → Back Masivo")
    await click_slicer(page, XPATH['grupo_dropdown'], "Abrir Grupo dropdown")
    await set_checkbox_state(page, XPATH['corporativo'], False, "Deselect Corporativo")
    await set_checkbox_state(page, XPATH['masivo'],      True,  "Select Masivo")
    await close_dropdown(page, XPATH['grupo_dropdown'], "Grupo dropdown")
    await wait_for_report(page)
    vals = await extract_chart_values(page, day_offset)
    result['Back Masivo'] = vals['amarillo']
    result['Nuevos_3']    = vals['naranja']
    result['Cerrado_3']   = vals['gris']

    # ── [4/4] Troncales → Back Troncales
    print("\n  [4/4] Troncales → Back Troncales")
    await click_slicer(page, XPATH['grupo_dropdown'], "Abrir Grupo dropdown")
    await set_checkbox_state(page, XPATH['masivo'],     False, "Deselect Masivo")
    await set_checkbox_state(page, XPATH['troncales'],  True,  "Select Troncales")
    await close_dropdown(page, XPATH['grupo_dropdown'], "Grupo dropdown")
    await wait_for_report(page)
    vals = await extract_chart_values(page, day_offset)
    result['Back Troncales'] = vals['amarillo']
    result['Nuevos_4']       = vals['naranja']
    result['Cerrado_4']      = vals['gris']

    # ── Desempeño → Back Total
    print("\n  Desempeño → Back Total")
    await click_slicer(page, XPATH['grupo_dropdown'], "Abrir Grupo dropdown")
    await set_checkbox_state(page, XPATH['troncales'],     False, "Deselect Troncales")
    await set_checkbox_state(page, XPATH['desempeño_check'], True, "Select Desempeño")
    await close_dropdown(page, XPATH['grupo_dropdown'], "Grupo dropdown")
    await page.keyboard.press('End')
    await asyncio.sleep(1)
    await wait_for_report(page)
    vals = await extract_chart_values(page, day_offset)
    result['Back Total_D'] = vals['amarillo']
    result['Nuevos_D1']    = vals['naranja']
    result['Cerrado_D1']   = vals['gris']

    # ── Degradacion → Back Degradación
    print("\n  Degradacion → Back Degradación")
    await set_checkbox_state(page, XPATH['desempeño_check'], True, "Deselect Desempeño")
    await click_slicer(page, XPATH['desempeño_expand'],  "Expand subgrupos Desempeño")
    await set_checkbox_state(page, XPATH['degradacion'],     True, "Select Degradacion")
    await close_dropdown(page, XPATH['grupo_dropdown'], "Grupo dropdown")
    await page.keyboard.press('End')
    await asyncio.sleep(1)
    await wait_for_report(page)
    vals = await extract_chart_values(page, day_offset)
    result['Back Degradación'] = vals['amarillo']
    result['Nuevos_D2']        = vals['naranja']
    result['Cerrado_D2']       = vals['gris']

    # ── Reclamaciones → Back Reclamaciones
    print("\n  Reclamaciones → Back Reclamaciones")
    await click_slicer(page, XPATH['grupo_dropdown'], "Abrir Grupo dropdown")
    await set_checkbox_state(page, XPATH['degradacion'],    False, "Deselect Degradacion")
    await set_checkbox_state(page, XPATH['reclamaciones'],  True,  "Select Reclamaciones")
    await close_dropdown(page, XPATH['grupo_dropdown'], "Grupo dropdown")
    await page.keyboard.press('End')
    await asyncio.sleep(1)
    await wait_for_report(page)
    vals = await extract_chart_values(page, day_offset)
    result['Back Reclamaciones'] = vals['amarillo']
    result['Nuevos_D3']          = vals['naranja']
    result['Cerrado_D3']         = vals['gris']

    # ── Reset: deselect Reclamaciones → cerrar (vacío)
    await click_slicer(page, XPATH['grupo_dropdown'], "Abrir Grupo dropdown")
    await set_checkbox_state(page, XPATH['reclamaciones'],  False, "Deselect Reclamaciones")
    await close_dropdown(page, XPATH['grupo_dropdown'], "Grupo dropdown")

    # Construir dicts separados para Afectacion y Desempeño
    afect = {
        'Back Total': result.get('Back Total'),
        'Nuevos_1': result.get('Nuevos_1'),
        'Cerrado_1': result.get('Cerrado_1'),
        'Back E&N': result.get('Back E&N'),
        'Nuevos_2': result.get('Nuevos_2'),
        'Cerrado_2': result.get('Cerrado_2'),
        'Back Masivo': result.get('Back Masivo'),
        'Nuevos_3': result.get('Nuevos_3'),
        'Cerrado_3': result.get('Cerrado_3'),
        'Back Troncales': result.get('Back Troncales'),
        'Nuevos_4': result.get('Nuevos_4'),
        'Cerrado_4': result.get('Cerrado_4'),
    }
    desemp = {
        'Back Total_D': result.get('Back Total_D'),
        'Nuevos_D1': result.get('Nuevos_D1'),
        'Cerrado_D1': result.get('Cerrado_D1'),
        'Back Degradación': result.get('Back Degradación'),
        'Nuevos_D2': result.get('Nuevos_D2'),
        'Cerrado_D2': result.get('Cerrado_D2'),
        'Back Reclamaciones': result.get('Back Reclamaciones'),
        'Nuevos_D3': result.get('Nuevos_D3'),
        'Cerrado_D3': result.get('Cerrado_D3'),
    }
    return {'afect': afect, 'desemp': desemp}


async def process_cicsa_filters(page, day_offset: int = 0) -> dict:
    """
    Procesa filtros para CICSA (Tabasco).
    Mismo flujo de Afectación y Desempeño.
    ALIADO: CICSA
    """
    result = {}
    print(f"\n📊 === ALIADO: CICSA (TABASCO) - TABLAS AFECTACIÓN Y DESEMPEÑO (día -{day_offset}) ===")

    # ── [1/4] Afectacion → Back Total (sin abrir slicer, por defecto)
    print("\n  [1/4] Afectacion → Back Total")
    await click_slicer(page, XPATH['grupo_dropdown'],    "Abrir Grupo dropdown")    
    await set_checkbox_state(page, XPATH['afectacion_check'], True, "Select Afectacion")
    await click_slicer(page, XPATH['afectacion_expand'], "Expand subgrupos Afectacion")
    await wait_for_report(page)
    vals = await extract_chart_values(page, day_offset)
    result['Back Total'] = vals['amarillo']
    result['Nuevos_1']   = vals['naranja']
    result['Cerrado_1']  = vals['gris']

    # ── [2/4] Corporativo → Back E&N
    print("\n  [2/4] Corporativo → Back E&N")    
    await click_slicer(page, XPATH['grupo_dropdown'],    "Abrir Grupo dropdown")    
    await set_checkbox_state(page, XPATH['afectacion_check'], True, "Deselect Afectacion")
    await click_slicer(page, XPATH['afectacion_expand'], "Expand subgrupos Afectacion")
    await set_checkbox_state(page, XPATH['corporativo'], True, "Select Corporativo")
    await close_dropdown(page, XPATH['grupo_dropdown'], "Grupo dropdown")
    await wait_for_report(page)
    vals = await extract_chart_values(page, day_offset)
    result['Back E&N']  = vals['amarillo']
    result['Nuevos_2']  = vals['naranja']
    result['Cerrado_2'] = vals['gris']

    # ── [3/4] Masivo → Back Masivo
    print("\n  [3/4] Masivo → Back Masivo")
    await click_slicer(page, XPATH['grupo_dropdown'], "Abrir Grupo dropdown")
    await set_checkbox_state(page, XPATH['corporativo'], False, "Deselect Corporativo")
    await set_checkbox_state(page, XPATH['masivo'],      True,  "Select Masivo")
    await close_dropdown(page, XPATH['grupo_dropdown'], "Grupo dropdown")
    await wait_for_report(page)
    vals = await extract_chart_values(page, day_offset)
    result['Back Masivo'] = vals['amarillo']
    result['Nuevos_3']    = vals['naranja']
    result['Cerrado_3']   = vals['gris']

    # ── [4/4] Troncales → Back Troncales
    print("\n  [4/4] Troncales → Back Troncales")
    await click_slicer(page, XPATH['grupo_dropdown'], "Abrir Grupo dropdown")
    await set_checkbox_state(page, XPATH['masivo'],     False, "Deselect Masivo")
    await set_checkbox_state(page, XPATH['troncales'],  True,  "Select Troncales")
    await close_dropdown(page, XPATH['grupo_dropdown'], "Grupo dropdown")
    await wait_for_report(page)
    vals = await extract_chart_values(page, day_offset)
    result['Back Troncales'] = vals['amarillo']
    result['Nuevos_4']       = vals['naranja']
    result['Cerrado_4']      = vals['gris']

    # ── Desempeño → Back Total
    print("\n  Desempeño → Back Total")
    await click_slicer(page, XPATH['grupo_dropdown'], "Abrir Grupo dropdown")
    await set_checkbox_state(page, XPATH['troncales'],     False, "Deselect Troncales")
    await set_checkbox_state(page, XPATH['desempeño_check'], True, "Select Desempeño")
    await close_dropdown(page, XPATH['grupo_dropdown'], "Grupo dropdown")
    await page.keyboard.press('End')
    await asyncio.sleep(1)
    await wait_for_report(page)
    vals = await extract_chart_values(page, day_offset)
    result['Back Total_D'] = vals['amarillo']
    result['Nuevos_D1']    = vals['naranja']
    result['Cerrado_D1']   = vals['gris']

    # ── Degradacion → Back Degradación
    print("\n  Degradacion → Back Degradación")
    await set_checkbox_state(page, XPATH['desempeño_check'], True, "Deselect Desempeño")
    await set_checkbox_state(page, XPATH['degradacion'],     True, "Select Degradacion")
    await close_dropdown(page, XPATH['grupo_dropdown'], "Grupo dropdown")
    await page.keyboard.press('End')
    await asyncio.sleep(1)
    await wait_for_report(page)
    vals = await extract_chart_values(page, day_offset)
    result['Back Degradación'] = vals['amarillo']
    result['Nuevos_D2']        = vals['naranja']
    result['Cerrado_D2']       = vals['gris']

    # ── Reclamaciones → Back Reclamaciones
    print("\n  Reclamaciones → Back Reclamaciones")
    await click_slicer(page, XPATH['grupo_dropdown'], "Abrir Grupo dropdown")
    await set_checkbox_state(page, XPATH['degradacion'],    False, "Deselect Degradacion")
    await set_checkbox_state(page, XPATH['reclamaciones'],  True,  "Select Reclamaciones")
    await close_dropdown(page, XPATH['grupo_dropdown'], "Grupo dropdown")
    await page.keyboard.press('End')
    await asyncio.sleep(1)
    await wait_for_report(page)
    vals = await extract_chart_values(page, day_offset)
    result['Back Reclamaciones'] = vals['amarillo']
    result['Nuevos_D3']          = vals['naranja']
    result['Cerrado_D3']         = vals['gris']
    await set_checkbox_state(page, XPATH['afectacion_check'], True, "Select Afectacion")


    # ── Reset: deselect Reclamaciones → cerrar (vacío)
    await click_slicer(page, XPATH['grupo_dropdown'], "Abrir Grupo dropdown")
    await set_checkbox_state(page, XPATH['reclamaciones'],  False, "Deselect Reclamaciones")
    await close_dropdown(page, XPATH['grupo_dropdown'], "Grupo dropdown")

    # Construir dicts separados para Afectacion y Desempeño
    afect = {
        'Back Total': result.get('Back Total'),
        'Nuevos_1': result.get('Nuevos_1'),
        'Cerrado_1': result.get('Cerrado_1'),
        'Back E&N': result.get('Back E&N'),
        'Nuevos_2': result.get('Nuevos_2'),
        'Cerrado_2': result.get('Cerrado_2'),
        'Back Masivo': result.get('Back Masivo'),
        'Nuevos_3': result.get('Nuevos_3'),
        'Cerrado_3': result.get('Cerrado_3'),
        'Back Troncales': result.get('Back Troncales'),
        'Nuevos_4': result.get('Nuevos_4'),
        'Cerrado_4': result.get('Cerrado_4'),
    }
    desemp = {
        'Back Total_D': result.get('Back Total_D'),
        'Nuevos_D1': result.get('Nuevos_D1'),
        'Cerrado_D1': result.get('Cerrado_D1'),
        'Back Degradación': result.get('Back Degradación'),
        'Nuevos_D2': result.get('Nuevos_D2'),
        'Cerrado_D2': result.get('Cerrado_D2'),
        'Back Reclamaciones': result.get('Back Reclamaciones'),
        'Nuevos_D3': result.get('Nuevos_D3'),
        'Cerrado_D3': result.get('Cerrado_D3'),
    }
    return {'afect': afect, 'desemp': desemp}


# ─────────────────────────────────────────────
# MAPEO DE ALIADOS A FUNCIONES DE FILTRADO
# ─────────────────────────────────────────────
ALIADO_FILTERS = {
    'CONECTAR': process_conectar_filters,
    'CICSA': process_cicsa_filters,
    'TABASCO': process_cicsa_filters,  # alias para CICSA
}

async def get_filter_function(aliado: str):
    """
    Retorna la función de filtrado correspondiente al aliado.
    
    Aliados disponibles:
    - CONECTAR → process_conectar_filters()
    - CICSA / TABASCO → process_cicsa_filters()
    
    Args:
        aliado: Nombre del aliado (CONECTAR, CICSA, TABASCO, etc.)
    
    Returns:
        La función async correspondiente para procesar filtros del aliado
        
    Raises:
        ValueError: Si el aliado no está registrado
    """
    aliado_upper = aliado.upper()
    if aliado_upper in ALIADO_FILTERS:
        return ALIADO_FILTERS[aliado_upper]
    else:
        raise ValueError(f"❌ Aliado desconocido: {aliado}. Disponibles: {list(ALIADO_FILTERS.keys())}")


def print_aliado_info(aliado: str):
    """
    Imprime información formateada sobre qué aliado se está procesando.
    
    Args:
        aliado: Nombre del aliado a identificar (CONECTAR, CICSA, TABASCO, etc.)
    """
    aliado_upper = aliado.upper()
    if aliado_upper == 'CONECTAR':
        print(f"\n{'='*60}")
        print(f"  🔷 PROCESANDO ALIADO: CONECTAR")
        print(f"{'='*60}")
    elif aliado_upper in ['CICSA', 'TABASCO']:
        print(f"\n{'='*60}")
        print(f"  🔷 PROCESANDO ALIADO: CICSA (TABASCO)")
        print(f"{'='*60}")
    else:
        print(f"\n{'='*60}")
        print(f"  🔷 PROCESANDO ALIADO: {aliado_upper}")
        print(f"{'='*60}")


def build_excel_data(sheet_name: str, afect: dict, desemp: dict) -> dict:
    """
    Construye el dict final para write_to_excel.
    Mapea las claves internas a los nombres reales de columna del Excel.
    """
    # Tabla Afectación - columnas reales del Excel
    afect_cols = {
        'Back Total':    afect.get('Back Total'),
        'Nuevos':        afect.get('Nuevos_1'),
        'Cerrado':       afect.get('Cerrado_1'),
        'Back E&N':      afect.get('Back E&N'),
        # Nuevos y Cerrado después de Back E&N usan el mismo nombre
        # openpyxl los diferencia por posición de columna — ver nota abajo
    }
    # NOTA: Como hay múltiples columnas "Nuevos" y "Cerrado",
    # usamos find_col_by_header que devuelve la PRIMERA coincidencia.
    # Para las siguientes usamos offset desde la columna Back X.
    # Esto se maneja en write_to_excel_advanced() más abajo.

    return {
        sheet_name: {
            'Afectacion': afect,
            'Desempeño':  desemp,
        }
    }

# ─────────────────────────────────────────────
# WRITE EXCEL AVANZADO (columnas duplicadas)
# ─────────────────────────────────────────────
def _normalize(s: str) -> str:
    """Normaliza string para comparación: minúsculas, sin tildes, sin espacios extra."""
    import unicodedata
    s = s.strip().lower()
    s = ''.join(c for c in unicodedata.normalize('NFD', s) if unicodedata.category(c) != 'Mn')
    return s

def write_to_excel_advanced(all_data: dict):
    """
    all_data = {
        '21/04/2026': {
            'Conectar': {'afect': {...}, 'desemp': {...}},
            'Tabasco':  {'afect': {...}, 'desemp': {...}},
        },
    }
    IMPORTANTE:
    - Abre una copia data_only=True para leer valores calculados de fórmulas (DATE, +1)
    - Abre otra copia normal para escribir y preservar fórmulas existentes
    - NO sobreescribe la columna de fecha (ya tiene fórmulas)
    - Matching flexible de nombre de hoja (sin tildes, sin mayúsculas)
    """
    wb_values = openpyxl.load_workbook(EXCEL_PATH, data_only=True)
    wb = openpyxl.load_workbook(EXCEL_PATH)

    # Mapa de nombre normalizado → nombre real de hoja
    sheet_map = {_normalize(name): name for name in wb.sheetnames}
    print(f"\n📋 Hojas disponibles en Excel: {wb.sheetnames}")

    for date_str, alias_data in all_data.items():
        target_date = date.fromisoformat(
            '-'.join(reversed(date_str.split('/')))  # dd/mm/yyyy → yyyy-mm-dd
        )
        print(f"\n📅 Escribiendo fecha: {date_str} → {target_date}")

        for sheet_name, tables in alias_data.items():
            # Matching flexible del nombre de hoja
            real_name = sheet_map.get(_normalize(sheet_name))
            if real_name is None:
                print(f"⚠️  Hoja '{sheet_name}' no encontrada. Hojas disponibles: {wb.sheetnames}")
                continue
            ws_values = wb_values[real_name]
            ws = wb[real_name]
            print(f"\n📄 Hoja: {real_name}")

            # ── Encontrar header rows (hay 2 tablas por hoja) ─────────────
            # Buscar filas que contengan encabezados clave de las tablas
            header_rows = []
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value and _normalize(str(cell.value)) in [
                        'afectacion', 'afectación', 'desempeno', 'desempeño'
                    ]:
                        if cell.row not in header_rows:
                            header_rows.append(cell.row)
                        break

            # Fallback: buscar por 'Back Total'
            if len(header_rows) < 2:
                for row in ws.iter_rows():
                    for cell in row:
                        if cell.value and _normalize(str(cell.value)) == 'back total':
                            if cell.row not in header_rows:
                                header_rows.append(cell.row)
                            if len(header_rows) >= 2:
                                break
                    if len(header_rows) >= 2:
                        break

            header_rows = sorted(set(header_rows))
            print(f"  Header rows encontradas: {header_rows}")

            if not header_rows:
                print(f"  ⚠️  No se encontraron filas de encabezado en hoja '{real_name}'")
                continue

            # ── Tabla Afectación ───────────────────────────────────────────
            if 'afect' in tables and header_rows:
                afect = tables['afect']
                h_row = header_rows[0]
                group_mapping = [
                    ('Back Total',     afect.get('Back Total'),     afect.get('Nuevos_1'),  afect.get('Cerrado_1')),
                    ('Back E&N',       afect.get('Back E&N'),       afect.get('Nuevos_2'),  afect.get('Cerrado_2')),
                    ('Back Masivo',    afect.get('Back Masivo'),    afect.get('Nuevos_3'),  afect.get('Cerrado_3')),
                    ('Back Troncales', afect.get('Back Troncales'), afect.get('Nuevos_4'),  afect.get('Cerrado_4')),
                ]
                _write_groups(ws, ws_values, h_row, group_mapping, target_date)

            # ── Tabla Desempeño ────────────────────────────────────────────
            if 'desemp' in tables and len(header_rows) > 1:
                desemp = tables['desemp']
                h_row = header_rows[1]
                group_mapping = [
                    ('Back Total',         desemp.get('Back Total_D'),       desemp.get('Nuevos_D1'), desemp.get('Cerrado_D1')),
                    ('Back Degradación',   desemp.get('Back Degradación'),   desemp.get('Nuevos_D2'), desemp.get('Cerrado_D2')),
                    ('Back Reclamaciones', desemp.get('Back Reclamaciones'), desemp.get('Nuevos_D3'), desemp.get('Cerrado_D3')),
                ]
                _write_groups(ws, ws_values, h_row, group_mapping, target_date)

    wb.save(EXCEL_PATH)
    print(f"\n💾 Excel guardado correctamente: {EXCEL_PATH}")

def _write_groups(ws, ws_values, header_row: int, group_mapping: list, target_date: date):
    """
    Para cada grupo (Back X, Nuevos, Cerrado):
    - Busca la columna 'Back X' en header_row
    - Nuevos = back_col + 1, Cerrado = back_col + 2
    - Busca la fila de la fecha usando el libro data_only para leer fórmulas
    - NUNCA escribe en la columna 1 (la de fechas, que tiene fórmulas)
    """
    # Mapa col_index → header normalizado para esta fila
    col_map = {}
    for cell in ws[header_row]:
        if cell.value:
            col_map[cell.column] = _normalize(str(cell.value))

    # ── Buscar fila de la fecha ────────────────────────────────────────────
    date_row = find_date_row(ws_values, target_date, max_col=20, start_row=header_row + 1)

    if date_row is None:
        print(f"  ⚠️  Fecha {target_date} no encontrada en esta tabla (header_row={header_row})")
        return

    print(f"  ✅ Fecha {target_date} → fila {date_row}")

    for back_name, back_val, nuevos_val, cerrado_val in group_mapping:
        # Buscar columna del Back (comparación normalizada)
        back_col = None
        norm_back = _normalize(back_name)
        for col_idx, hdr in col_map.items():
            if hdr == norm_back:
                back_col = col_idx
                break

        if back_col is None:
            print(f"  ⚠️  Columna '{back_name}' no encontrada en fila {header_row}")
            continue

        # Nunca tocar col 1 (fechas con fórmulas)
        nuevos_col  = back_col + 1
        cerrado_col = back_col + 2

        if back_val is not None and back_col > 1:
            ws.cell(row=date_row, column=back_col,    value=back_val)
        if nuevos_val is not None and nuevos_col > 1:
            ws.cell(row=date_row, column=nuevos_col,  value=nuevos_val)
        if cerrado_val is not None and cerrado_col > 1:
            ws.cell(row=date_row, column=cerrado_col, value=cerrado_val)

        print(f"  ✏️  {back_name}={back_val} | Nuevos={nuevos_val} | Cerrado={cerrado_val} → fila {date_row}")

# ─────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────
async def main():
    print("=" * 60)
    print("  AUTOMATIZACION POWER BI -> EXCEL")
    print("  Claro - Seguimiento BackLog OTs Fija")
    print("=" * 60)

    async with async_playwright() as p:
        # ── Configurar browser ────────────────────────────────────────────
        # launch_persistent_context guarda la sesión en user_data_dir automáticamente
        # (como un perfil real de Chrome) — no necesita storage_state separado
        BROWSER_DATA = Path(__file__).parent / "browser_data"
        BROWSER_DATA.mkdir(exist_ok=True)

        first_run = not any(BROWSER_DATA.iterdir()) if BROWSER_DATA.exists() else True
        if first_run:
            print("\n🔑 Primera ejecución — se pedirá login manual.")
        else:
            print(f"\n🔑 Usando sesión guardada en: {BROWSER_DATA}")

        context = await p.chromium.launch_persistent_context(
            user_data_dir=str(BROWSER_DATA),
            headless=False,  # Cambiar a True en producción tras confirmar que funciona
            args=["--start-maximized"],
        )

        page = await context.new_page()

        # ── Navegar al reporte ─────────────────────────────────────────────
        print(f"\n🌐 Navegando al reporte...")
        await page.goto(REPORT_URL, wait_until="domcontentloaded", timeout=60000)

        # ── Verificar si necesita login ────────────────────────────────────
        # Esperar hasta 10s a ver si redirige a Microsoft login
        for _ in range(10):
            await asyncio.sleep(1)
            current_url = page.url
            if "login" in current_url.lower() or "microsoftonline" in current_url.lower():
                break
            if "powerbi" in current_url.lower():
                break

        current_url = page.url
        if "login" in current_url.lower() or "microsoftonline" in current_url.lower():
            print("  ⚠️  Sesion de Power BI requerida - renovando sesion guardada...")
        else:
            print("  ✅ Login automatico exitoso")

        # Esperar que cargue el gráfico
        print("  ⏳ Esperando que cargue el reporte...")
        await wait_for_report(page)
        print("  ✅ Reporte cargado")

        # ── Preguntar si ayer fue festivo ──────────────────────────────────
        # Calcular fechas y offsets a procesar
        target_dates = get_target_dates()
        offsets = get_day_offsets()
        # Ejemplo martes normal:    target_dates=[21/04],                   offsets=[1]
        # Ejemplo martes+festivo:   target_dates=[18/04,19/04,20/04,21/04], offsets=[4,3,2,1]
        # Ejemplo lunes:            target_dates=[19/04,20/04,21/04],        offsets=[3,2,1]

        print(f"\n📅 Hoy: {date.today().strftime('%d/%m/%Y (%A)')}")
        print(f"📅 Fechas a procesar: {[d.strftime('%d/%m/%Y') for d in target_dates]}")
        print(f"📊 Offsets en gráfico: {offsets} (0=hoy en el gráfico, 1=ayer, ...)")

        # all_data estructura: { fecha_str: { 'Conectar': {...}, 'Tabasco': {...} } }
        all_data = {}

        for i, (target_date, day_offset) in enumerate(zip(target_dates, offsets)):
            date_str = target_date.strftime('%d/%m/%Y')
            print(f"\n{'═'*60}")
            print(f"  📅 PROCESANDO FECHA {i+1}/{len(target_dates)}: {date_str} (offset={day_offset})")
            print(f"{'═'*60}")
            all_data[date_str] = {}

            # ── Recargar página para cada día (excepto el primero) ──────────
            if i > 0:
                print(f"\n🔄 Recargando página para procesar {date_str}...")
                await page.reload(wait_until="domcontentloaded", timeout=60000)
                await asyncio.sleep(3)  # Esperar que cargue
                print("  ✅ Página recargada")

            # ── Verificar login (solo primera vez) ──────────────────────────
            if i == 0:
                # Esperar hasta 10s a ver si redirige a Microsoft login
                for _ in range(10):
                    await asyncio.sleep(1)
                    current_url = page.url
                    if "login" in current_url.lower() or "microsoftonline" in current_url.lower():
                        break
                    if "powerbi" in current_url.lower():
                        break

                current_url = page.url
                if "login" in current_url.lower() or "microsoftonline" in current_url.lower():
                    print("⚠️  Sesion expirada — renueva la sesion ejecutando poweraut.py manualmente una vez.")
                    await context.close()
                    return
                else:
                    print("  Login automatico exitoso")

            # Esperar que cargue el gráfico
            print("  ⏳ Esperando que cargue el reporte...")
            await wait_for_report(page)
            print("  ✅ Reporte cargado")

            # ── Filtro base: R3 Occidente ──────────────────────────────────────
            await apply_base_filters(page)

            # ── ALIADO 1: CONECTAR ─────────────────────────────────────────
            aliado_1 = "CONECTAR"
            print_aliado_info(aliado_1)  # Detecta y imprime info del aliado
            await select_aliado(page, aliado_1)
            filter_func_1 = await get_filter_function(aliado_1)
            conectar_data = await filter_func_1(page, day_offset)
            all_data[date_str]['Conectar'] = conectar_data

            # ── ALIADO 2: CICSA ────────────────────────────────────────────
            aliado_2 = "CICSA"
            print_aliado_info(aliado_2)  # Detecta y imprime info del aliado
            # Deseleccionar CONECTAR via el dropdown de aliado
            await click_slicer(page, XPATH['aliado_dropdown'], "Abrir Aliado dropdown")
            await set_checkbox_state(page, XPATH['conectar'], False, "Deselect CONECTAR")
            await close_dropdown(page, XPATH['aliado_dropdown'], "Aliado dropdown")

            # Limpiar todos los checkboxes de Grupo/Clasificación antes de CICSA
            await limpiar_grupo_clasificacion(page)

            await select_aliado(page, aliado_2)
            filter_func_2 = await get_filter_function(aliado_2)
            tabasco_data = await filter_func_2(page, day_offset)
            all_data[date_str]['Tabasco'] = tabasco_data

            # Resetear: deseleccionar CICSA via dropdown
            await click_slicer(page, XPATH['aliado_dropdown'], "Abrir Aliado dropdown")
            await set_checkbox_state(page, XPATH['cicsa'], False, "Deselect CICSA")
            await close_dropdown(page, XPATH['aliado_dropdown'], "Aliado dropdown")

        await context.close()

    # ── Escribir Excel ─────────────────────────────────────────────────────
    print("\n" + "═" * 50)
    print("  ESCRIBIENDO EN EXCEL")
    print("═" * 50)
    write_to_excel_advanced(all_data)

    # ── NO enviamos el correo aquí ─────────────────────────────────────────
    # El correo lo controla el agente desde el dashboard.
    # Cuando el usuario confirma "Enviar correo", el agente ejecuta:
    #   python enviar_correo.py
    # que se encarga de hacer el envío real.
    print("\n✅ PROCESO COMPLETADO EXITOSAMENTE")
    print("   El Excel fue actualizado. Confirma el envío del correo en el dashboard.")


if __name__ == "__main__":
    asyncio.run(main())