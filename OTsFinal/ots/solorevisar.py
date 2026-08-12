"""
Script AUTÓNOMO para procesar OTs desde SharePoint.
SOLO busca OTs, las analiza y las agrega a la hoja 'cruce' al final.

Flujo:
1. Lee las OTs desde la hoja 'OTs' del Excel
2. Busca cada OT en SharePoint usando 4 estrategias de búsqueda
3. Descarga el Word, cuenta imágenes
4. Guarda en memoria las OTs con ≥3 imágenes
5. AL FINAL: pega TODAS las OTs que cumplen en la hoja 'cruce'
6. Muestra resumen en terminal
"""

import os
import time
import re
from openpyxl import load_workbook
from docx import Document
from playwright.sync_api import sync_playwright

# ════════════════════════════════════════════════════════════════════════════
# CONFIGURACIÓN
# ════════════════════════════════════════════════════════════════════════════

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SESSION_FILE = os.path.join(BASE_DIR, "estado.json")
SHAREPOINT_BASE = "https://claromovilco.sharepoint.com/_layouts/15/sharepoint.aspx?q={OT}&v=%2Fsearch"


def normalizar_numero_ot(valor):
    """
    Normaliza un número de OT/WO.

    - Elimina espacios y puntos finales.
    - Convierte a mayúsculas.
    - Quita caracteres no alfanuméricos.
    """
    if valor is None:
        return None

    ot_str = str(valor).strip()
    if not ot_str:
        return None

    ot_str = re.sub(r"[\s\.\,\;\:]+$", "", ot_str)
    ot_str = ot_str.upper()
    ot_str = re.sub(r"\s+", "", ot_str)
    ot_str = re.sub(r"[^A-Z0-9]", "", ot_str)

    return ot_str

# Ruta del archivo Excel destino (contiene la hoja 'OTs' y la hoja 'cruce')
DESTINO_PATH = os.path.join(BASE_DIR, "REPORTES TECNICOS ALIADOS Copia.xlsx")

# Carpeta temporal para descargar los Word (se eliminan después)
CARPETA_DESCARGAS = r"C:\Users\38518871\Downloads"

# Número mínimo de imágenes para considerar la OT como "cumplida"
MIN_IMAGENES = 3


# ════════════════════════════════════════════════════════════════════════════
# FUNCIONES PARA LECTURA DE IMÁGENES EN DOCUMENTOS WORD
# ════════════════════════════════════════════════════════════════════════════

def contar_imagenes_en_elemento(elemento):
    """
    Cuenta las imágenes en un elemento (párrafo, tabla, etc).
    """
    ns_drawing = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
    
    # Contar imágenes inline (insertas directamente)
    imagenes_inline = len(elemento.findall(f'.//{{{ns_drawing}}}inline'))
    
    # Contar imágenes anchor (flotantes con ajuste de texto)
    imagenes_anchor = len(elemento.findall(f'.//{{{ns_drawing}}}anchor'))
    
    return imagenes_inline + imagenes_anchor


def contar_imagenes_en_documento_word(ruta_documento):
    """
    Analiza un documento Word descargado y cuenta el total de imágenes.
    Retorna el total de imágenes encontradas.
    """
    try:
        # Verificar que el archivo existe
        if not os.path.exists(ruta_documento):
            print(f"❌ Error: El archivo no existe en {ruta_documento}")
            return 0
        
        # Abrir el documento
        doc = Document(ruta_documento)
        print(f"  → Archivo abierto: {os.path.basename(ruta_documento)}")
        
        total_imagenes = 0
        
        for elemento in doc.element.body:
            # Procesar párrafos
            if elemento.tag.endswith('}p'):
                imagenes = contar_imagenes_en_elemento(elemento)
                if imagenes > 0:
                    total_imagenes += imagenes
            
            # Procesar tablas
            elif elemento.tag.endswith('}tbl'):
                imagenes = contar_imagenes_en_elemento(elemento)
                if imagenes > 0:
                    total_imagenes += imagenes
        
        print(f"  → Imágenes encontradas: {total_imagenes}")
        return total_imagenes
    
    except Exception as e:
        print(f"⚠ Error contando imágenes: {e}")
        return 0


# ════════════════════════════════════════════════════════════════════════════
# FUNCIONES PARA EXCEL
# ════════════════════════════════════════════════════════════════════════════

def extraer_ots_de_hoja_OTs(destino_path):
    """
    Extrae los números OT/WO desde la hoja 'OTs' del archivo destino.
    Lee la columna A desde la fila 1 (sin encabezado).
    """
    try:
        wb = load_workbook(destino_path, read_only=True, data_only=True)
        if "OTs" not in wb.sheetnames:
            print("⚠ No se encontró la hoja 'OTs' en el archivo destino")
            wb.close()
            return []

        ws = wb["OTs"]
        ots = []
        for fila in ws.iter_rows(min_col=1, max_col=1, values_only=True):
            valor = fila[0]
            ot_normalizado = normalizar_numero_ot(valor)
            if ot_normalizado:
                ots.append(ot_normalizado)

        wb.close()
        print(f"✓ OTs encontradas en hoja 'OTs': {len(ots)}")
        return ots

    except Exception as e:
        print(f"⚠ Error extrayendo OTs de la hoja 'OTs': {e}")
        return []


def obtener_ultima_fila_real(ws):
    """
    Busca la última fila que realmente tiene datos en la hoja.
    Revisa solo la columna A para mayor velocidad.
    """
    for fila in range(ws.max_row, 0, -1):
        if ws.cell(row=fila, column=1).value not in (None, ""):
            return fila
    return 1


def agregar_ots_a_cruce(destino_path, lista_ots, estado="Entregado"):
    """
    Agrega múltiples OTs a la hoja "cruce" del archivo Excel con el estado especificado.
    Esta función se ejecuta UNA SOLA VEZ al final del proceso.
    
    Args:
        destino_path: ruta del archivo Excel
        lista_ots: lista de números de OT a agregar
        estado: estado a poner en la columna ESTADO (por defecto "Entregado")
    
    Returns:
        int: número de OTs agregadas
    """
    if not lista_ots:
        print("⚠ No hay OTs para agregar a la hoja 'cruce'")
        return 0
    
    try:
        print(f"\n📝 Agregando {len(lista_ots)} OTs a la hoja 'cruce'...")
        
        # Cargar el archivo
        wb = load_workbook(destino_path)
        
        # Validar que la hoja 'cruce' existe
        if "cruce" not in wb.sheetnames:
            print(f"❌ Error: No se encontró la hoja 'cruce'")
            return 0
        
        ws = wb["cruce"]
        
        # Encontrar la última fila REAL con datos
        ultima_fila = obtener_ultima_fila_real(ws)
        
        # Encontrar las columnas OT y ESTADO
        col_ot = None
        col_estado = None
        
        for col in range(1, ws.max_column + 1):
            header = ws.cell(row=1, column=col).value
            if header and "OT" in str(header).upper():
                col_ot = col
            if header and "ESTADO" in str(header).upper():
                col_estado = col
        
        if not col_ot or not col_estado:
            print(f"❌ Error: No se encontraron las columnas OT o ESTADO en la hoja 'cruce'")
            return 0
        
        # Agregar todas las OTs de una vez
        fila_actual = ultima_fila + 1
        for ot in lista_ots:
            ws.cell(row=fila_actual, column=col_ot).value = ot
            ws.cell(row=fila_actual, column=col_estado).value = estado
            fila_actual += 1
        
        # Expandir la tabla (ListObject) que contenga las columnas OT y ESTADO
        tabla_objetivo = None
        nombre_objetivo = None
        for nombre_tabla in ws.tables:
            tabla = ws.tables[nombre_tabla]
            encabezados = [col.name.upper() for col in tabla.tableColumns]
            if any("OT" in h for h in encabezados) and any("ESTADO" in h for h in encabezados):
                tabla_objetivo = tabla
                nombre_objetivo = nombre_tabla
                break
        
        if tabla_objetivo:
            ref_actual = tabla_objetivo.ref  # Ej: "A1:B100"
            match = re.match(r"([A-Z]+)(\d+):([A-Z]+)(\d+)", ref_actual)
            if match:
                col_ini, fila_ini, col_fin, fila_fin = match.groups()
                nuevo_ref = f"{col_ini}{fila_ini}:{col_fin}{fila_actual - 1}"
                tabla_objetivo.ref = nuevo_ref
                print(f"  → Tabla '{nombre_objetivo}' expandida: {ref_actual} → {nuevo_ref}")
        else:
            print(f"  ⚠ No se encontró tabla con columnas OT y ESTADO para expandir")
        
        # Guardar el archivo
        wb.save(destino_path)
        print(f"✅ {len(lista_ots)} OTs agregadas a la hoja 'cruce' con estado '{estado}'")
        
        return len(lista_ots)
        
    except Exception as e:
        print(f"❌ Error agregando OTs a cruce: {e}")
        import traceback
        traceback.print_exc()
        return 0


# ════════════════════════════════════════════════════════════════════════════
# BÚSQUEDA Y DESCARGA EN SHAREPOINT (CON LAS 4 ESTRATEGIAS)
# ════════════════════════════════════════════════════════════════════════════

def descargar_google_docs_pw(page, context, numero_ot):
    """
    Descarga el Google Docs como archivo Word usando expect_download de Playwright.
    Implementa múltiples estrategias de búsqueda para encontrar el documento.
    Guarda el archivo en la carpeta de descargas con nombre que incluye el numero_ot.
    Retorna una tupla: (ruta_archivo_descargado, url_documento)
    """
    downloads = r"C:\Users\38518871\Downloads"
    url_documento = page.url
    archivo_destino = None

    try:
        print(f"  → Buscando documento Word para OT {numero_ot}...")

        # Esperar a que carguen los resultados
        try:
            page.wait_for_selector("li", timeout=30000)
        except Exception:
            print(f"  ⚠ No aparecieron resultados en la búsqueda")
            return None, url_documento

        # Estrategia 1: Buscar por aria-label en article (más preciso)
        print("  → Estrategia 1: Buscando por aria-label en article...")
        article_encontrado = None
        try:
            articulos = page.query_selector_all("article")
            for article in articulos:
                aria_label = article.get_attribute("aria-label") or ""
                # Si el aria-label contiene la OT exacta y es DOCX
                if numero_ot in aria_label and ("DOCX" in aria_label or "Word" in aria_label):
                    article_encontrado = article
                    print(f"  ✓ Encontrado por aria-label: {aria_label[:100]}...")
                    break
        except Exception as e:
            print(f"  → Estrategia 1 falló: {e}")

        # Estrategia 2: Buscar por texto visible en h2/a
        if not article_encontrado:
            print("  → Estrategia 2: Buscando por texto visible en h2/a...")
            try:
                enlaces = page.query_selector_all("h2 a")
                for enlace in enlaces:
                    texto = enlace.inner_text() or ""
                    if numero_ot in texto:
                        # Buscar el article padre
                        article = enlace.query_selector("xpath=ancestor::article")
                        if article:
                            aria_label = article.get_attribute("aria-label") or ""
                            if "DOCX" in aria_label or "Word" in aria_label:
                                article_encontrado = article
                                print(f"  ✓ Encontrado por texto visible: {texto}")
                                break
            except Exception as e:
                print(f"  → Estrategia 2 falló: {e}")

        # Estrategia 3: Buscar en cualquier li que contenga la OT
        if not article_encontrado:
            print("  → Estrategia 3: Buscando en lista de resultados...")
            try:
                lista_items = page.query_selector_all("li")
                for li in lista_items:
                    texto = li.inner_text() or ""
                    if numero_ot in texto:
                        # Verificar si contiene un article
                        article = li.query_selector("article")
                        if article:
                            aria_label = article.get_attribute("aria-label") or ""
                            if "DOCX" in aria_label or "Word" in aria_label:
                                article_encontrado = article
                                print(f"  ✓ Encontrado en li con texto: {texto[:100]}...")
                                break
            except Exception as e:
                print(f"  → Estrategia 3 falló: {e}")

        # Estrategia 4: Buscar por XPATH directo con contains
        if not article_encontrado:
            print("  → Estrategia 4: Buscando por XPATH directo...")
            try:
                # Buscar article que contenga la OT en aria-label
                xpath_article = f"//article[contains(@aria-label, '{numero_ot}')]"
                article_encontrado = page.query_selector(xpath_article)
                if article_encontrado:
                    aria_label = article_encontrado.get_attribute("aria-label") or ""
                    if "DOCX" in aria_label or "Word" in aria_label:
                        print(f"  ✓ Encontrado por XPATH directo")
            except Exception as e:
                print(f"  → Estrategia 4 falló: {e}")

        # Verificar si encontramos el artículo
        if not article_encontrado:
            print(f"  ⚠ No se encontró ningún resultado para OT {numero_ot} después de todas las estrategias")
            
            # Intentar con búsqueda más flexible (puede ser que no sea un Word)
            try:
                # Buscar cualquier article que contenga la OT (sin filtrar por DOCX)
                xpath_flexible = f"//article[contains(@aria-label, '{numero_ot}')]"
                article_flexible = page.query_selector(xpath_flexible)
                if article_flexible:
                    aria_label = article_flexible.get_attribute("aria-label") or ""
                    print(f"  → Encontrado artículo para OT {numero_ot} pero podría no ser Word: {aria_label[:100]}...")
                    # Si es Excel, lo ignoramos
                    if "XLSX" in aria_label or "Excel" in aria_label:
                        print(f"  ⚠ El resultado es un archivo Excel, no Word. Saltando...")
                        return None, url_documento
                    else:
                        # Si no es Excel, intentamos descargar igual
                        article_encontrado = article_flexible
                        print(f"  → Se intentará descargar el archivo (no se pudo verificar tipo)")
            except Exception as e:
                print(f"  → Búsqueda flexible falló: {e}")
            
            if not article_encontrado:
                return None, url_documento

        # Ahora que tenemos el article, buscar el botón "Más opciones"
        li_padre = article_encontrado.query_selector("xpath=ancestor::li")
        elemento_busqueda = article_encontrado if article_encontrado else li_padre
        
        if not elemento_busqueda:
            print(f"  ⚠ No se encontró elemento contenedor para la OT {numero_ot}")
            return None, url_documento

        # Buscar botón de más opciones
        boton_mas_opciones = elemento_busqueda.query_selector("button[aria-label='Más opciones']")
        if not boton_mas_opciones:
            boton_mas_opciones = elemento_busqueda.query_selector("button[aria-label='More options']")
        
        if not boton_mas_opciones:
            # Intentar buscar en todo el li
            if li_padre:
                boton_mas_opciones = li_padre.query_selector("button[aria-label='Más opciones']")
                if not boton_mas_opciones:
                    boton_mas_opciones = li_padre.query_selector("button[aria-label='More options']")
        
        if not boton_mas_opciones:
            print(f"  ⚠ No se encontró botón 'Más opciones' para OT {numero_ot}")
            return None, url_documento

        # Hacer clic en más opciones
        boton_mas_opciones.click()
        print("  → Botón 'Más opciones' clickeado")
        page.wait_for_timeout(2000)

        # Usar expect_download para capturar la descarga
        print("  → Esperando inicio de descarga...")
        with page.expect_download(timeout=60000) as download_info:
            # Buscar y hacer clic en Descargar
            try:
                # Intentar varias opciones para el botón de descarga
                download_btn = page.wait_for_selector("span:has-text('Descargar')", timeout=5000)
                download_btn.click()
            except:
                try:
                    download_btn = page.wait_for_selector("span:has-text('Download')", timeout=5000)
                    download_btn.click()
                except:
                    # Buscar cualquier botón que contenga "Descargar" o "Download"
                    download_btn = page.wait_for_selector("button:has-text('Descargar'), button:has-text('Download')", timeout=5000)
                    download_btn.click()
            
            print("  → Botón 'Descargar' clickeado")

        # Obtener el objeto de descarga
        download = download_info.value
        url_documento = page.url
        print(f"  → URL del documento: {url_documento}")

        # Nombre sugerido por el navegador
        nombre_original = download.suggested_filename
        print(f"  → Nombre del archivo: {nombre_original}")

        # Guardar con nombre que incluye el numero_ot
        extension = os.path.splitext(nombre_original)[1] if nombre_original else ".docx"
        nombre_destino = f"{numero_ot}_{nombre_original}" if nombre_original else f"{numero_ot}.docx"
        archivo_destino = os.path.join(downloads, nombre_destino)

        download.save_as(archivo_destino)
        print(f"  ✓ Archivo guardado en: {archivo_destino}")

        # Verificar que el archivo existe y tiene contenido
        if os.path.exists(archivo_destino) and os.path.getsize(archivo_destino) > 0:
            print(f"  ✓ Descarga verificada ({os.path.getsize(archivo_destino)} bytes)")
            return archivo_destino, url_documento
        else:
            print(f"  ⚠ El archivo descargado está vacío o no existe")
            return None, url_documento

    except Exception as e:
        print(f"  ⚠ Error descargando documento: {e}")
        import traceback
        traceback.print_exc()
        return None, url_documento


def buscar_ot_en_sharepoint(page, context, numero_ot, indice_actual, total_ots, ots_cumplen):
    """
    Busca una OT en SharePoint usando Playwright, descarga el Google Docs, 
    lee imágenes y GUARDA EN MEMORIA si tiene ≥3 imágenes.
    
    Args:
        page: instancia de Playwright Page
        context: instancia de Playwright BrowserContext
        numero_ot: número de OT a buscar (ej: "OT4955502")
        indice_actual: número de OT actual (1-based)
        total_ots: total de OTs a procesar
        ots_cumplen: lista para almacenar las OTs que cumplen con ≥3 imágenes
    
    Returns:
        bool: True si cumple con ≥3 imágenes, False en caso contrario
    """
    try:
        print(f"\n🔍 [{indice_actual}/{total_ots}] Buscando OT {numero_ot} en SharePoint...")

        # Construir URL de búsqueda en SharePoint
        ingresar_sharepoint = SHAREPOINT_BASE.replace("{OT}", numero_ot)
        page.goto(ingresar_sharepoint, wait_until="domcontentloaded")
        page.wait_for_timeout(3000)
        
        # Buscar el input de búsqueda
        buscar_ot = page.wait_for_selector("input[role='combobox']", timeout=30000)
        buscar_ot.fill("")
        buscar_ot.fill(numero_ot)
        print(f"  → Texto '{numero_ot}' ingresado en búsqueda")
        page.wait_for_timeout(2000)
        
        # Hacer click en el botón de búsqueda
        boton_buscar_ot = page.wait_for_selector("button[aria-label*='Buscar']", timeout=30000)
        boton_buscar_ot.click()
        print(f"  → Botón de búsqueda clickeado")
        page.wait_for_timeout(3000)
        
        # ════════════════════════════════════════════════════════════════
        # Descargar documento, contar imágenes y guardar en memoria
        # ════════════════════════════════════════════════════════════════
        
        url_documento = None
        archivo_descargado, url_documento = descargar_google_docs_pw(page, context, numero_ot)      

        if archivo_descargado:
            # Contar las imágenes en el documento Word descargado
            cantidad_imagenes = contar_imagenes_en_documento_word(archivo_descargado)
            # Eliminar archivo temporal después de usarlo
            try:
                os.remove(archivo_descargado)
                print(f"  🗑 Archivo eliminado: {archivo_descargado}")
            except Exception as e:
                print(f"  ⚠ No se pudo eliminar el archivo: {e}")
            print(f"✓ [{indice_actual}/{total_ots}] OT {numero_ot} - Imágenes encontradas en documento: {cantidad_imagenes}")
            
            # Si tiene ≥3 imágenes → cumple: guardar en memoria
            if cantidad_imagenes >= MIN_IMAGENES:
                ots_cumplen.append(numero_ot)
                print(f"  ✅ OT {numero_ot} CUMPLE con {cantidad_imagenes} imágenes. Agregada a lista de cumplidas.")
                return True
            else:
                print(f"  ⚠ [{indice_actual}/{total_ots}] OT {numero_ot} tiene {cantidad_imagenes} imagen/es (necesita ≥{MIN_IMAGENES}). NO cumple.")
                return False
            
        else:
            print(f"  ⚠ [{indice_actual}/{total_ots}] No se encontró documento Word para OT {numero_ot}. NO cumple.")
            return False
        
    except Exception as e:
        print(f"❌ [{indice_actual}/{total_ots}] Error buscando OT en SharePoint: {e}")
        import traceback
        traceback.print_exc()
        return False


# ════════════════════════════════════════════════════════════════════════════
# ORQUESTACIÓN PRINCIPAL
# ════════════════════════════════════════════════════════════════════════════

def procesar_ots_en_sharepoint():
    """
    Flujo completo OPTIMIZADO:
      1. Lee las OTs desde la hoja 'OTs' del Excel.
      2. Abre Playwright con la sesión guardada.
      3. Recorre cada OT: busca, descarga, cuenta imágenes, GUARDA EN MEMORIA si cumple.
      4. AL FINAL: agrega TODAS las OTs que cumplieron a la hoja 'cruce' (UNA VEZ).
      5. Muestra en terminal el resumen de OTs que cumplieron.
    """
    print("=" * 80)
    print("🚀 INICIANDO PROCESAMIENTO DE OTs EN SHAREPOINT")
    print("=" * 80)
    
    # Verificar que existe el archivo de sesión
    if not os.path.exists(SESSION_FILE):
        print(
            f"\n❌ No se encontró '{SESSION_FILE}'.\n"
            "   Ejecuta primero 'guardar_sesion.py' para guardar tu sesión\n"
            "   de SharePoint y luego vuelve a correr este script."
        )
        return

    # Verificar que existe el archivo Excel
    if not os.path.exists(DESTINO_PATH):
        print(f"\n❌ Error: No se encontró el archivo destino: {DESTINO_PATH}")
        return

    # Extraer OTs desde la hoja 'OTs'
    lista_ots = extraer_ots_de_hoja_OTs(DESTINO_PATH)
    if not lista_ots:
        print("⚠ No se encontraron OTs para procesar en la hoja 'OTs'")
        return

    total_ots = len(lista_ots)
    print(f"\n🔍 Se encontraron {total_ots} OTs para buscar:")
    for i, ot in enumerate(lista_ots, start=1):
        print(f"  {i}. {ot}")

    # Lista para almacenar las OTs que cumplen con ≥3 imágenes
    ots_cumplen = []

    print(f"\n✓ Iniciando Playwright con sesión guardada ({SESSION_FILE})...")

    with sync_playwright() as p:
        browser = p.chromium.launch(
            headless=True,
            args=["--disable-blink-features=AutomationControlled"],
        )

        context = browser.new_context(
            storage_state=SESSION_FILE,
            viewport={"width": 1280, "height": 800},
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/120.0.0.0 Safari/537.36"
            ),
        )

        page = context.new_page()
        sharepoint_url = SHAREPOINT_BASE.replace("{OT}", "test")

        print(f"  → Cargando SharePoint: {sharepoint_url}")
        page.goto(sharepoint_url, wait_until="domcontentloaded", timeout=30_000)

        # Verificar que la sesión sigue activa
        if "login.microsoftonline.com" in page.url or "login.live.com" in page.url:
            print(
                "\n⚠  La sesión de Microsoft expiró.\n"
                "   Ejecuta 'guardar_sesion.py' para renovarla y vuelve a correr el bot."
            )
            browser.close()
            return

        print("  ✓ Sesión SharePoint activa\n")
        print("=" * 80)
        print("🔄 PROCESANDO OTs...")
        print("=" * 80)

        # Procesar cada OT y guardar en memoria las que cumplen
        for indice, numero_ot in enumerate(lista_ots, start=1):
            buscar_ot_en_sharepoint(
                page, context, numero_ot, indice, total_ots, ots_cumplen
            )
            page.wait_for_timeout(2000)  # Pequeña pausa entre OTs

        browser.close()

    # ════════════════════════════════════════════════════════════════
    # FINAL: Agregar TODAS las OTs que cumplieron a la hoja 'cruce'
    # ════════════════════════════════════════════════════════════════
    print("\n" + "=" * 80)
    print("📋 RESUMEN FINAL DE OTs CUMPLIDAS")
    print("=" * 80)
    
    if ots_cumplen:
        print(f"✅ OTs que CUMPLEN con ≥{MIN_IMAGENES} imágenes ({len(ots_cumplen)}):")
        for i, ot in enumerate(ots_cumplen, start=1):
            print(f"  {i}. {ot}")
        
        # Agregar todas las OTs cumplidas a la hoja 'cruce' (UNA VEZ)
        cantidad_agregadas = agregar_ots_a_cruce(DESTINO_PATH, ots_cumplen, "Entregado")
        print(f"\n✅ Se agregaron {cantidad_agregadas} OTs a la hoja 'cruce'")
    else:
        print(f"⚠ No hay OTs que cumplan con ≥{MIN_IMAGENES} imágenes")

    print("\n✅ Procesamiento completado exitosamente")


# ════════════════════════════════════════════════════════════════════════════
# EJECUCIÓN PRINCIPAL
# ════════════════════════════════════════════════════════════════════════════

if __name__ == "__main__":
    try:
        procesar_ots_en_sharepoint()
    except Exception as e:
        print("\n" + "=" * 60)
        print("❌ ERROR DURANTE LA EJECUCIÓN:")
        print("=" * 60)
        import traceback
        traceback.print_exc()
        input("\nPresiona Enter para salir...")