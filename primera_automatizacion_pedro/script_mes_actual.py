"""
Automatización Power BI → Descarga Excel "Base Incidentes"
Claro - TRF Comparación Regional

Flujo:
  1. Login (persistente vía browser_data, igual que poweraut.py)
  2. Click bookmark "TRF COMPARACIÓN REG."
  3. Drill-through en tile "Detalles TKS"
  4. Drill-through en tile "Base Incidentes"
  5. Filtro Fecha: hace scroll en la lista (virtualizada) y selecciona
     automáticamente el período más reciente (YYYY-MM)
  6. Filtro Clasificación Segmento: "Seleccionar todo"
  7. Filtro Regional: "R3 OCCIDENTE"
  8. Espera 15s y descarga el Excel
  9. Renombra/mueve el archivo descargado a base_mes_actual.xlsx
"""

import asyncio
import re
import shutil
from datetime import datetime
from pathlib import Path
from playwright.async_api import async_playwright

# ─────────────────────────────────────────────
# CONFIGURACIÓN
# ─────────────────────────────────────────────
REPORT_URL = "https://app.powerbi.com/reportEmbed?reportId=f2af0493-ad8b-4b59-80ee-5dcc0719912c&autoAuth=true&ctid=46bb22b8-4c2c-40ff-8360-7b6334821279"

SCRIPT_DIR = Path(__file__).parent
OUTPUT_PATH = SCRIPT_DIR / "base_mes_actual.xlsx"
BROWSER_DATA = SCRIPT_DIR / "browser_data"

# ─────────────────────────────────────────────
# XPATHS
# ─────────────────────────────────────────────
XPATH = {
    'bookmark_trf':       "//div[@role='button' and contains(@class,'bookmarkNavigator')][.//div[normalize-space()='TRF COMPARACIÓN REG.']]",
    'tile_detalles_tks':  "//*[normalize-space()='Detalles TKS']/preceding-sibling::*[local-name()='svg']//*[local-name()='path' and @data-sub-selection-object-name='tile_default']",
    'tile_base_incidentes': "//*[normalize-space()='Base Incidentes']/ancestor::div[contains(@class,'visual')][1]//*[local-name()='path' and @data-sub-selection-object-name='tile_default']",

    'fecha_dropdown':     "//div[@role='combobox' and @aria-label='fecha']//i[contains(@class,'dropdown-chevron')]",
    'fecha_items_text':   "//div[contains(@class,'slicer-dropdown-popup')]//div[contains(@class,'slicerItemContainer')]",
    'fecha_checkbox_tpl': "//div[contains(@class,'slicer-dropdown-popup')]//div[contains(@class,'slicerItemContainer') and @title='{FECHA}']//span[contains(@class,'checkbox')]",

    'segmento_dropdown':  "//div[@aria-label='Clasificacion Segmento']//i[contains(@class,'chevron-down') or contains(@class,'chevron-up')]",
    'segmento_select_all': "//div[@title='Seleccionar todo']//span[contains(@class,'checkbox')]",

    'regional_dropdown':  "//div[@role='combobox' and @aria-label='regional']//i[contains(@class,'dropdown-chevron')]",
    'r3_occidente':       "//div[contains(@class,'slicerItemContainer') and .//span[normalize-space()='R3 OCCIDENTE']]//span[contains(@class,'checkbox')]",

    'download_link_1':    "//div[@role='link' and contains(@aria-label,'Base de datos incidentes')]",
    'download_link_2':    "//div[@role='link' and contains(@aria-label,'Base de datos incidentes')]//div[contains(@class,'imageContainer')]",
}

# ─────────────────────────────────────────────
# HELPERS GENÉRICOS (mismo patrón que poweraut.py)
# ─────────────────────────────────────────────
async def wait_for_report(page, extra_seconds: float = 2.0):
    """Espera a que el reporte / visual cargue."""
    await asyncio.sleep(extra_seconds)
    try:
        await page.wait_for_load_state("networkidle", timeout=15000)
    except Exception:
        pass


async def robust_click(page, xpath: str, label: str = "", timeout: int = 15000):
    """Click con fallback a JS click si el elemento está tapado o con tabindex raro."""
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


async def close_dropdown(page, chevron_xpath: str, label: str = ""):
    """Vuelve a clickear el chevron para cerrar el desplegable."""
    ok = await robust_click(page, chevron_xpath, f"Cerrar {label}")
    if not ok:
        await page.keyboard.press("Escape")
    await asyncio.sleep(0.5)


# ─────────────────────────────────────────────
# LOGIN / SESIÓN
# ─────────────────────────────────────────────
async def ensure_logged_in(page):
    """Espera a ver si redirige a login de Microsoft; si sí, pide login manual."""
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
# SCROLL EN LISTA VIRTUALIZADA DEL SLICER DE FECHA
# ─────────────────────────────────────────────
# El scrollbar visible en el slicer es una barra "falsa" (plugin tipo
# jquery.scrollbar: divs con clases 'scroll-element', 'scroll-bar', etc.).
# El contenido real puede tener overflow oculto por CSS, así que en vez de
# adivinar nombres de clase, subimos por los padres del primer ítem y
# detectamos el contenedor real por comportamiento: el primer ancestro cuyo
# scrollHeight sea mayor que su clientHeight (o sea, el que realmente tiene
# más contenido del que se ve).

async def _get_fecha_scroll_handle(page):
    """
    Busca el contenedor 'scroll-content' que gestiona el scroll real en
    los dropdowns de Power BI.

    .slicer-dropdown-popup es el contenedor raíz del menú desplegado y
    .scroll-content es el div con el overflow real (el scrollbar visible
    es una barra falsa aparte, que no sirve para scrollear vía JS).
    """
    selector = ".slicer-dropdown-popup .scroll-content"
    scroll_locator = page.locator(selector)

    if await scroll_locator.count() > 0:
        return scroll_locator.first

    print("  ⚠️  No se pudo localizar el contenedor .scroll-content")
    return None


async def scroll_fecha_container_to_bottom(page):
    """Fuerza el scroll del contenedor real de fecha hasta el final."""
    scroll_el = await _get_fecha_scroll_handle(page)
    if scroll_el is None:
        print("  ⚠️  No se encontró el contenedor real con scroll para 'fecha'.")
        return
    try:
        # Varios empujones por si hay renderizado perezoso al llegar al fondo
        for _ in range(4):
            await scroll_el.evaluate("el => { el.scrollTop = el.scrollHeight; }")
            await asyncio.sleep(0.4)
    except Exception:
        pass


async def _read_visible_fecha_periods(page):
    """
    Lee los períodos (YYYY-MM) desde el atributo `title` de los
    slicerItemContainer actualmente presentes en el DOM (más confiable
    que leer el texto interno del span, que puede variar de estilo).
    """
    locator = page.locator(f"xpath={XPATH['fecha_items_text']}")
    if await locator.count() == 0:
        return []
    titles = await locator.evaluate_all("els => els.map(el => el.getAttribute('title'))")
    periodos = []
    for t in titles:
        if not t:
            continue
        t = t.strip()
        if re.match(r"^\d{4}-\d{1,2}$", t):
            periodos.append(t)
    return periodos


async def collect_all_fecha_periods(page, max_iterations: int = 80, stable_limit: int = 3):
    """
    Hace scroll progresivo (de arriba hacia abajo) dentro del contenedor
    REAL de la lista del slicer de fecha, recolectando todos los períodos
    YYYY-MM que van apareciendo, hasta llegar al final de la lista.
    """
    scroll_el = await _get_fecha_scroll_handle(page)
    todos = set()

    if scroll_el is None:
        print("  ⚠️  No se encontró contenedor real de scroll para 'fecha'; "
              "se leerán solo los ítems actualmente visibles.")
        for t in await _read_visible_fecha_periods(page):
            todos.add(t)
        return todos

    # Partir siempre desde arriba para no perder períodos
    try:
        await scroll_el.evaluate("el => { el.scrollTop = 0; }")
        await asyncio.sleep(0.3)
    except Exception:
        pass

    last_top = -1
    stable_count = 0

    for i in range(max_iterations):
        # 1) Leer los ítems actualmente visibles en el DOM
        for t in await _read_visible_fecha_periods(page):
            todos.add(t)

        # 2) Hacer scroll hacia abajo dentro del contenedor real
        try:
            scroll_info = await scroll_el.evaluate(
                """el => {
                    el.scrollTop = el.scrollTop + el.clientHeight * 0.8;
                    return { top: el.scrollTop, max: el.scrollHeight - el.clientHeight };
                }"""
            )
        except Exception:
            break

        await asyncio.sleep(0.35)

        current_top = scroll_info.get("top", 0)
        max_top = scroll_info.get("max", 0)

        if current_top <= last_top or current_top >= max_top:
            stable_count += 1
        else:
            stable_count = 0
        last_top = current_top

        if stable_count >= stable_limit:
            # lectura final ya en el fondo
            for t in await _read_visible_fecha_periods(page):
                todos.add(t)
            break

    return todos


# ─────────────────────────────────────────────
# FILTRO DE FECHA — detecta el período más reciente
# ─────────────────────────────────────────────
async def select_latest_fecha(page):
    """
    Abre el dropdown de fecha, hace scroll para recolectar todos los
    períodos (la lista está virtualizada), selecciona el más reciente
    y cierra el dropdown.
    """
    print("\n🔧 Filtro Fecha: detectando período más reciente (con scroll)...")
    await robust_click(page, XPATH['fecha_dropdown'], "Abrir dropdown Fecha")
    await asyncio.sleep(1.0)

    periodos = await collect_all_fecha_periods(page)
    print(f"  📋 Períodos encontrados (tras scroll): {sorted(periodos)}")

    candidatos = []
    for t in periodos:
        m = re.match(r"^(\d{4})-(\d{1,2})$", t)
        if m:
            candidatos.append((int(m.group(1)), int(m.group(2)), t))

    if not candidatos:
        raise RuntimeError(
            "No se pudo detectar ningún período con formato YYYY-MM en el slicer de fecha "
            "ni siquiera después de hacer scroll. Revisa XPATH['fecha_items_text'], "
            "el contenedor de scroll, o el formato real del texto."
        )

    candidatos.sort(key=lambda x: (x[0], x[1]))
    fecha_mas_reciente = candidatos[-1][2]
    print(f"  🟢 Período más reciente detectado: {fecha_mas_reciente}")

    checkbox_xpath = XPATH['fecha_checkbox_tpl'].format(FECHA=fecha_mas_reciente)

    # El contenedor debería haber quedado scrolleado cerca del final (donde
    # normalmente está la fecha más reciente), pero por seguridad reintentamos
    # forzando el scroll al fondo si el primer click falla.
    ok = await robust_click(page, checkbox_xpath, f"Seleccionar fecha {fecha_mas_reciente}", timeout=5000)
    if not ok:
        await scroll_fecha_container_to_bottom(page)
        await robust_click(page, checkbox_xpath, f"Reintento seleccionar fecha {fecha_mas_reciente}")

    # Cerrar el dropdown de fecha (volver a click en el chevron)
    await close_dropdown(page, XPATH['fecha_dropdown'], "dropdown Fecha")

    return fecha_mas_reciente


# ─────────────────────────────────────────────
# FILTROS SEGMENTO / REGIONAL
# ─────────────────────────────────────────────
async def select_all_segmento(page):
    print("\n🔧 Filtro Clasificación Segmento: Seleccionar todo")
    await robust_click(page, XPATH['segmento_dropdown'], "Abrir dropdown Segmento")
    await asyncio.sleep(1.0)
    await robust_click(page, XPATH['segmento_select_all'], "Seleccionar todo (Segmento)")
    await close_dropdown(page, XPATH['segmento_dropdown'], "dropdown Segmento")


async def select_regional_r3(page):
    print("\n🔧 Filtro Regional: R3 OCCIDENTE")
    await robust_click(page, XPATH['regional_dropdown'], "Abrir dropdown Regional")
    await asyncio.sleep(1.0)
    await robust_click(page, XPATH['r3_occidente'], "Seleccionar R3 OCCIDENTE")
    # No se cierra explícitamente: el flujo original solo indica seleccionar y luego esperar/descargar.
    # Si el dropdown tapa el botón de descarga, descomentar la siguiente línea:
    # await close_dropdown(page, XPATH['regional_dropdown'], "dropdown Regional")


# ─────────────────────────────────────────────
# DESCARGA
# ─────────────────────────────────────────────
async def download_base_incidentes(page) -> Path:
    """
    Intenta descargar con el xpath principal; si no dispara la descarga,
    reintenta con el xpath del imageContainer interno.
    """
    print("\n⬇️  Descargando Base de datos incidentes...")

    for attempt, xpath in enumerate([XPATH['download_link_1'], XPATH['download_link_2']], start=1):
        try:
            elem = page.locator(f'xpath={xpath}')
            await elem.wait_for(state="visible", timeout=15000)
            async with page.expect_download(timeout=30000) as download_info:
                try:
                    await elem.click(timeout=5000)
                except Exception:
                    await elem.evaluate("el => el.click()")
            download = await download_info.value
            tmp_path = SCRIPT_DIR / download.suggested_filename
            await download.save_as(tmp_path)
            print(f"  ✅ Descarga exitosa (intento {attempt}): {tmp_path.name}")
            return tmp_path
        except Exception as e:
            print(f"  ⚠️  Intento {attempt} falló ({xpath[:50]}...): {e}")
            continue

    raise RuntimeError("❌ No se pudo descargar el archivo con ninguno de los dos xpaths.")


def rename_to_base_mes_actual(downloaded_path: Path) -> Path:
    """Mueve/renombra el archivo descargado a base_mes_actual.xlsx (sobrescribe si ya existe)."""
    if OUTPUT_PATH.exists():
        OUTPUT_PATH.unlink()
    shutil.move(str(downloaded_path), str(OUTPUT_PATH))
    print(f"  💾 Archivo renombrado y guardado como: {OUTPUT_PATH}")
    return OUTPUT_PATH


# ─────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────
async def main():
    print("=" * 60)
    print("  AUTOMATIZACIÓN POWER BI → Base Incidentes")
    print("  Claro - TRF Comparación Regional")
    print("=" * 60)

    BROWSER_DATA.mkdir(exist_ok=True)

    async with async_playwright() as p:
        context = await p.chromium.launch_persistent_context(
            user_data_dir=str(BROWSER_DATA),
            headless=False,  # Cambiar a True en producción tras confirmar que funciona
            accept_downloads=True,
            args=["--start-maximized"],
        )
        page = await context.new_page()

        print("\n🌐 Navegando al reporte...")
        await page.goto(REPORT_URL, wait_until="domcontentloaded", timeout=60000)
        await ensure_logged_in(page)
        await wait_for_report(page)
        print("  ✅ Reporte cargado")

        # ── 1) Bookmark TRF COMPARACIÓN REG. ────────────────────────────
        print("\n🔖 Aplicando bookmark: TRF COMPARACIÓN REG.")
        await robust_click(page, XPATH['bookmark_trf'], "Bookmark TRF COMPARACIÓN REG.")
        await wait_for_report(page)

        # ── 2) Drill-through: Detalles TKS ──────────────────────────────
        print("\n🔎 Drill-through: Detalles TKS")
        await robust_click(page, XPATH['tile_detalles_tks'], "Tile Detalles TKS")
        await wait_for_report(page, extra_seconds=3.0)

        # ── 3) Drill-through: Base Incidentes ───────────────────────────
        print("\n🔎 Drill-through: Base Incidentes")
        await robust_click(page, XPATH['tile_base_incidentes'], "Tile Base Incidentes")
        await wait_for_report(page, extra_seconds=3.0)

        # ── 4) Filtro Fecha (período más reciente, con scroll) ──────────
        fecha_sel = await select_latest_fecha(page)
        await wait_for_report(page)

        # ── 5) Filtro Clasificación Segmento: seleccionar todo ──────────
        await select_all_segmento(page)
        await wait_for_report(page)

        # ── 6) Filtro Regional: R3 OCCIDENTE ─────────────────────────────
        await select_regional_r3(page)
        await wait_for_report(page)

        # ── 7) Esperar 15s antes de descargar ────────────────────────────
        print("\n⏳ Esperando 15s a que el visual termine de refrescar...")
        await asyncio.sleep(15)

        # ── 8) Descargar y renombrar ─────────────────────────────────────
        downloaded_path = await download_base_incidentes(page)
        final_path = rename_to_base_mes_actual(downloaded_path)

        await context.close()

    print("\n✅ PROCESO COMPLETADO")
    print(f"   Período procesado: {fecha_sel}")
    print(f"   Archivo final:     {final_path}")


if __name__ == "__main__":
    asyncio.run(main())