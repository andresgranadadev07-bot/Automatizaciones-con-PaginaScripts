import sys
from selenium import webdriver
from selenium.webdriver.chrome.service import Service as ChromeService
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.by import By
from selenium.webdriver.support.wait import WebDriverWait
import time
import base64
from datetime import datetime, timedelta
import os
import glob
import re
import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from docx import Document
import shutil
from playwright.sync_api import sync_playwright

# Constantes para Playwright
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


# ════════════════════════════════════════════════════════════════════════════
# FUNCIONES PARA LECTURA DE IMÁGENES EN DOCUMENTOS WORD
# ════════════════════════════════════════════════════════════════════════════

def hay_salto_pagina(elemento):
    """
    Verifica si un párrafo tiene un salto de página explícito.
    """
    ns = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
    
    # Buscar en las propiedades del párrafo
    pPr = elemento.find('.//w:pPr', ns)
    if pPr is not None:
        # Buscar salto de página explícito
        pageBreakBefore = pPr.find('.//w:pageBreakBefore', ns)
        if pageBreakBefore is not None:
            return True
    
    # Buscar en los runs para saltos de página
    runs = elemento.findall('.//w:r', ns)
    for run in runs:
        br = run.find('.//w:br', ns)
        if br is not None:
            tipo = br.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}type')
            if tipo == 'page':
                return True
    
    return False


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
        
        ns = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
        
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


def sort_downloaded_basefibra():
    """Busca el archivo más reciente que comience con 'Base_fibra_procesada' en la
    carpeta de Descargas (el número al final es dinámico, ej: Base_fibra_procesada_12216).
    Luego:
      1. Lee TODOS los registros de la hoja 'Data' (equivale a Ctrl+A / seleccionar todo).
      2. Ordena los datos por la columna 'Date' (equivale a Data → Sort → Sort by: Date → OK).
      3. Aplica un filtro sobre la columna 'regional' dejando únicamente el valor "occidente".
      4. Si aparece un messagebox de advertencia, se ignora (pandas/openpyxl no lo muestra).
      5. Reescribe la hoja con los datos ordenados y filtrados y guarda el archivo (equivale a guardar).
      6. Copia los datos a la hoja "Procesada" del archivo destino.
      7. Actualiza la tabla pivote del archivo destino.
    """
    downloads = os.path.join(os.path.expanduser("~"), "Downloads")
    # El sufijo numérico es dinámico, por eso usamos wildcard
    pattern = os.path.join(downloads, "Base_fibra_procesada*.*")
    print(f"Buscando archivo con patrón: {pattern}")

    filepath = None
    for _ in range(60):  # esperar hasta 60 segundos por el archivo
        candidates = glob.glob(pattern)
        # ignorar descargas incompletas de Chrome (.crdownload)
        candidates = [f for f in candidates if not f.endswith(".crdownload")]
        if candidates:
            # tomar el más reciente en caso de que haya varios
            filepath = max(candidates, key=os.path.getmtime)
            break
        time.sleep(1)

    if not filepath:
        print("No se encontró el archivo descargado en el directorio de Descargas")
        return

    print(f"Archivo encontrado: {filepath}")

    try:
        # ── PASO 1: Leer TODOS los registros de la hoja 'Data' ──────────────────
        # Equivale a hacer Ctrl+A (seleccionar todo) en la hoja Data
        df = pd.read_excel(filepath, sheet_name="Data")
        print(f"Total de registros leídos de la hoja 'Data': {len(df)}")

        # ── PASO 2: Ordenar por columna 'Date' ──────────────────────────────────
        # Equivale a: Data → Sort → Sort by: Date → Ascending → OK
        # Si la columna Date no es datetime, la convertimos para asegurar orden correcto
        if not pd.api.types.is_datetime64_any_dtype(df["Date"]):
            df["Date"] = pd.to_datetime(df["Date"], format="%Y-%m-%d %H:%M:%S", errors="coerce")
                
        df_sorted = df.sort_values(by="Date", ascending=True, na_position="last")
        print("Datos ordenados por 'Date' de forma ascendente")
                
        df_sorted = df.sort_values(by="Date", ascending=True, na_position="last")
        print("Datos ordenados por 'Date' de forma ascendente")

        # ── PASO 3: Filtrar regional == 'occidente' ─────────────────────────────
        if "Regional" in df_sorted.columns:
            df_sorted = df_sorted[df_sorted["Regional"].astype(str).str.lower() == "occidente"]
            print(f"Filtrado por regional 'occidente'; registros restantes: {len(df_sorted)}")
        else:
            print("Advertencia: no se encontró la columna 'Regional'; no se aplicó filtro")

        # ── PASO 4: Reescribir la hoja 'Data' con los datos ordenados ───────────
        # Usamos openpyxl en modo 'a' (append) con if_sheet_exists='replace'
        # para preservar las demás hojas del libro intacta
        with pd.ExcelWriter(
            filepath,
            engine="openpyxl",
            mode="a",
            if_sheet_exists="replace"
        ) as writer:
            df_sorted.to_excel(writer, sheet_name="Data", index=False)

            # Ajuste opcional: aplicar formato de fecha a la columna Date
            # para que Excel la muestre correctamente
            wb = writer.book
            ws = wb["Data"]

            # Identificar la columna 'Date' en la hoja para dar formato
            date_col_idx = None
            for col_idx, cell in enumerate(ws[1], start=1):
                if cell.value == "Date":
                    date_col_idx = col_idx
                    break

            if date_col_idx:
                col_letter = get_column_letter(date_col_idx)
                for row in ws.iter_rows(
                    min_row=2,
                    min_col=date_col_idx,
                    max_col=date_col_idx
                ):
                    for cell in row:
                        if cell.value is not None:
                            cell.number_format = "DD/MM/YYYY"

        # ── PASO 5: Archivo guardado ─────────────────────────────────────────────
        # El ExcelWriter al salir del 'with' guarda y cierra el archivo
        # (equivale a presionar Guardar en Excel)
        print(f"Archivo guardado correctamente: {filepath}")

        # ── PASO 6: Copiar datos a archivo destino ─────
        primera_fila_pegada, ultima_fila_pegada = copy_data_to_target_and_refresh_pivot(df_sorted)
        
        return primera_fila_pegada, ultima_fila_pegada

    except KeyError:
        print("Error: No se encontró la columna 'Date' en la hoja 'Data'. "
              "Verifica el nombre exacto de la columna en el archivo.")
        return None, None
    except Exception as e:
        print(f"Error procesando el Excel: {e}")
        return None, None


def extraer_ots_de_hoja_OTs(destino_path):
    """
    Extrae los números OT/WO desde la hoja 'OTs' del archivo destino.
    Lee la columna A desde la fila 1 (sin encabezado).

    Args:
        destino_path: ruta del archivo Excel

    Returns:
        list: lista de OTs a procesar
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

def copy_data_to_target_and_refresh_pivot(df_source):
    """
    Copia datos desde el DataFrame origen (columnas A a BM, fila 2 en adelante)
    al archivo destino en la hoja 'Procesada'.
    Los datos se pegan a partir de la última fila con registro.
    Luego retorna el rango de filas pegadas para posterior procesamiento de OTs.
    
    Returns:
        tuple: (primera_fila_pegada, ultima_fila_pegada) en formato de archivo Excel (1-based)
    """
    # Ruta del archivo destino
    destino_path = os.path.join(BASE_DIR, "REPORTES TECNICOS ALIADOS Copia.xlsx")
    time.sleep(5)


    # Validar que el archivo destino existe
    if not os.path.exists(destino_path):
        print(f"❌ Error: No se encontró el archivo destino: {destino_path}")
        return None, None
    
    print(f"\n✓ Copiando datos al archivo destino...")
    
    try:
        # MÉTODO 1: Intentar con openpyxl (con opciones para ignorar características no soportadas)
        try:
            wb_destino = load_workbook(destino_path, data_only=False, keep_vba=False)
            time.sleep(15)
        except Exception as e:
            print(f"⚠ openpyxl tuvo problemas al cargar el archivo. Intentando con pandas...")
            # MÉTODO 2: Usar pandas como alternativa
            return copy_data_with_pandas(df_source, destino_path)
        
        # Validar que la hoja 'Procesada' existe
        if "Procesada" not in wb_destino.sheetnames:
            print(f"❌ Error: No se encontró la hoja 'Procesada' en el archivo destino")
            return None, None
        
        ws_destino = wb_destino["Procesada"]
        
        # Encontrar la última fila REAL con datos
        ultima_fila_destino = obtener_ultima_fila_real(ws_destino)

        print(f"  → Última fila REAL con datos en destino: {ultima_fila_destino}")

        # Los datos nuevos irán justo debajo
        primera_fila_nueva = ultima_fila_destino + 1
        
        # Seleccionar solo las columnas A a BM del DataFrame origen
        # Las columnas van de A (1) a BM (65)
        columnas_a_copiar = df_source.columns.tolist()[:65]  # A hasta BM = 65 columnas
        df_a_copiar = df_source[columnas_a_copiar].copy()
        
        print(f"  → Copiando {len(df_a_copiar)} registros y {len(columnas_a_copiar)} columnas (A a BM)")
        
        # Escribir los datos en el archivo destino usando openpyxl
        for row_idx, row_values in enumerate(df_a_copiar.values, start=primera_fila_nueva):
            for col_idx, value in enumerate(row_values, start=1):
                cell = ws_destino.cell(row=row_idx, column=col_idx)
                cell.value = value
        
        # Guardar el archivo destino
        wb_destino.save(destino_path)
        nueva_ultima_fila = primera_fila_nueva + len(df_a_copiar) - 1
        print(f"  → Datos pegados correctamente. Nueva última fila: {nueva_ultima_fila}")

        _copiar_formulas_bo_br(ws_destino, wb_destino, nueva_ultima_fila, destino_path)

        
        # Primera fila pegada Excel (ej: 102) → índice pandas 100; última fila (ej: 151) → índice pandas 149
        return (primera_fila_nueva - 2, nueva_ultima_fila - 2)
        
    except Exception as e:
        print(f"❌ Error al copiar datos: {e}")
        import traceback
        traceback.print_exc()
        return None, None

def _copiar_formulas_bo_br(ws, wb, last_row_data, destino_path):
    """
    Extiende las fórmulas de las columnas BO, BP, BQ y BR
    desde la última fila que ya tiene fórmula hasta 'last_row_data'.
    Guarda el libro al finalizar.
    """
    print("\n  ✓ Extendiendo fórmulas en columnas BO–BR...")

    FORMULA_COLS = ["BO", "BP", "BQ", "BR"]

    # Buscar la última fila que ya tiene fórmula en alguna de las 4 columnas
    last_row_formula = None
    for row in range(last_row_data, 0, -1):
        for col in FORMULA_COLS:
            val = ws[f"{col}{row}"].value
            if val and isinstance(val, str) and val.startswith("="):
                last_row_formula = row
                break
        if last_row_formula is not None:
            break

    if last_row_formula is None:
        print("  ⚠ No se encontraron fórmulas en BO, BP, BQ o BR. No se extienden fórmulas.")
        return

    print(f"  → Última fila con fórmulas: {last_row_formula}")
    print(f"  → Última fila con datos:    {last_row_data}")

    if last_row_formula >= last_row_data:
        print("  → Las fórmulas ya llegan hasta la última fila con datos. Nada que hacer.")
        return

    # Copiar y ajustar las fórmulas fila a fila
    for row in range(last_row_formula + 1, last_row_data + 1):
        for col in FORMULA_COLS:
            formula = ws[f"{col}{last_row_formula}"].value
            if formula and isinstance(formula, str) and formula.startswith("="):
                # Reemplazar referencias de fila de la fórmula fuente por la fila destino
                new_formula = formula.replace(str(last_row_formula), str(row))
                ws[f"{col}{row}"] = new_formula

    wb.save(destino_path)
    print(f"  ✓ Fórmulas extendidas desde fila {last_row_formula + 1} hasta fila {last_row_data}.")

def copy_data_with_pandas(df_source, destino_path):
    """
    Alternativa usando pandas para copiar datos cuando openpyxl falla.
    Esto es más robusto con archivos complejos que tienen tablas pivote.
    
    Returns:
        tuple: (primera_fila_pegada, ultima_fila_pegada) en índice pandas (0-based)
    """
    print(f"  → Usando método alternativo con pandas...")

    try:
        # Intentar leer la hoja destino; si no existe o falla, usar DataFrame vacío
        try:
            df_destino = pd.read_excel(destino_path, sheet_name="Procesada")
            ultima_fila_destino = len(df_destino)
            print(f"  → Última fila en destino: {len(df_destino) + 1}")
        except Exception:
            df_destino = pd.DataFrame()
            ultima_fila_destino = 0
            print("  → Hoja 'Procesada' no encontrada o vacía. Se creará nueva hoja.")

        # Seleccionar solo las columnas A a BM del DataFrame origen
        columnas_a_copiar = df_source.columns.tolist()[:65]  # A hasta BM = 65 columnas
        df_a_copiar = df_source[columnas_a_copiar].copy()

        print(f"  → Copiando {len(df_a_copiar)} registros y {len(columnas_a_copiar)} columnas (A a BM)")

        # Registrar el índice inicial para el rango de datos pegados
        primera_fila_pegada = ultima_fila_destino

        # Concatenar los datos forzando un nuevo índice para que se pegue justo después
        # de las filas existentes (evita huecos por índices duplicados)
        if df_destino.empty:
            df_combinado = pd.concat([df_destino, df_a_copiar], ignore_index=True, sort=False)
        else:
            # Alinear columnas: mantener las columnas del destino y añadir las nuevas
            all_cols = list(df_destino.columns)
            for c in df_a_copiar.columns:
                if c not in all_cols:
                    all_cols.append(c)
            df_destino = df_destino.reindex(columns=all_cols)
            df_a_copiar = df_a_copiar.reindex(columns=all_cols)
            df_combinado = pd.concat([df_destino, df_a_copiar], ignore_index=True, sort=False)

        # Escribir el resultado en el archivo destino (reemplazando la hoja Procesada)
        with pd.ExcelWriter(destino_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            df_combinado.to_excel(writer, sheet_name='Procesada', index=False)

        ultima_fila_pegada = len(df_combinado) - 1
        print(f"  → Datos pegados correctamente con pandas. Nueva última fila: {len(df_combinado) + 1}")
        
        # Retornar el rango de filas pegadas (índices pandas)
        return (primera_fila_pegada, ultima_fila_pegada)

    except Exception as e:
        print(f"❌ Error al copiar datos con pandas: {e}")
        import traceback
        traceback.print_exc()
        return None, None


def debug_sharepoint_results(page, numero_ot):
    """
    Función de debug para inspeccionar los resultados de SharePoint
    """
    print(f"\n🔍 DEBUG: Inspeccionando resultados para {numero_ot}")
    
    # Mostrar todos los articles
    articulos = page.query_selector_all("article")
    print(f"  → Articles encontrados: {len(articulos)}")
    for i, article in enumerate(articulos):
        aria_label = article.get_attribute("aria-label") or ""
        print(f"    Article {i+1}: {aria_label[:150]}...")
        
        # Buscar texto que contenga la OT
        texto = article.inner_text() or ""
        if numero_ot in texto:
            print(f"    ✓ Contiene {numero_ot} en texto")
        if numero_ot in aria_label:
            print(f"    ✓ Contiene {numero_ot} en aria-label")
    
    # Mostrar todos los li
    lista_items = page.query_selector_all("li")
    print(f"  → List items encontrados: {len(lista_items)}")
    for i, li in enumerate(lista_items[:10]):  # Mostrar primeros 10
        texto = li.inner_text() or ""
        if numero_ot in texto:
            print(f"    Li {i+1}: {texto[:100]}...")
    
    # Mostrar todos los enlaces
    enlaces = page.query_selector_all("h2 a")
    print(f"  → Enlaces encontrados: {len(enlaces)}")
    for i, enlace in enumerate(enlaces):
        texto = enlace.inner_text() or ""
        if numero_ot in texto:
            print(f"    Enlace {i+1}: {texto}")


def descargar_google_docs_pw(page, context, numero_ot):
    """
    Descarga el Google Docs como archivo Word usando expect_download de Playwright.
    Implementa múltiples estrategias de búsqueda para encontrar el documento.
    Guarda el archivo en C:/Users/38518871/Downloads con nombre que incluye el numero_ot.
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
            # Esperar a que aparezca un article que contenga la OT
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
        # Buscar dentro del article o en el li padre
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

def buscar_ot_en_sharepoint(page, context, numero_ot, destino_path, carpeta_temporal_imagenes, indice_actual, total_ots, ots_cumplen):
    """
    Busca una OT en SharePoint usando Playwright, descarga el Google Docs, lee imágenes y guarda en memoria si tiene ≥3 imágenes.
    
    Args:
        page: instancia de Playwright Page
        context: instancia de Playwright BrowserContext
        numero_ot: número de OT a buscar (ej: "OT4955502")
        destino_path: ruta del archivo Excel destino
        carpeta_temporal_imagenes: ruta de la carpeta temporal para descargar el documento
        indice_actual: número de OT actual (1-based)
        total_ots: total de OTs a procesar
        ots_cumplen: lista para almacenar las OTs que cumplen con ≥3 imágenes
    
    Returns:
        bool: True si cumple con ≥3 imágenes, False en caso contrario
    """
    try:
        print(f"\n🔍 [{indice_actual}/{total_ots}] Buscando OT {numero_ot} en SharePoint...")

        # Construir URL de búsqueda en SharePoint
        ingresar_sharepoint = f"https://claromovilco.sharepoint.com/_layouts/15/sharepoint.aspx?q={numero_ot}&v=%2Fsearch"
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
        
        # Descargar el Google Docs como archivo Word
        url_documento = None  # valor por defecto en caso de que falle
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
            if cantidad_imagenes >= 3:
                ots_cumplen.append(numero_ot)
                print(f"  ✅ OT {numero_ot} CUMPLE con {cantidad_imagenes} imágenes. Agregada a lista de cumplidas.")
                return True
            else:
                # Tiene informe pero menos de 3 fotos → no cumple
                print(f"  ⚠ [{indice_actual}/{total_ots}] OT {numero_ot} tiene {cantidad_imagenes} imagen/es (necesita ≥3). NO cumple.")
                return False
            
        else:
            # No tiene informe Word → no cumple
            print(f"  ⚠ [{indice_actual}/{total_ots}] No se encontró documento Word para OT {numero_ot}. NO cumple.")
            return False
        
    except Exception as e:
        print(f"❌ [{indice_actual}/{total_ots}] Error buscando OT en SharePoint: {e}")
        import traceback
        traceback.print_exc()
        return False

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
        import re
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

def procesar_ots_con_playwright(ots, destino_path, carpeta_temporal_imagenes):
    """
    Usa Playwright con la sesión guardada en SESSION_FILE para:
    - Buscar cada OT en SharePoint.
    - Detectar link a Google Docs en los resultados.
    - Contar imágenes reales dentro del documento.
    - Guardar en memoria las OTs que cumplen (≥3 imágenes).
    - Al final, agregar TODAS las OTs que cumplen a la hoja 'cruce'.
    
    Ventajas vs Selenium:
    ✅ Sesión Microsoft reutilizable (no login cada vez)
    ✅ Menos detección de automatización
    ✅ Más rápido y estable con Microsoft 365
    """
    if not os.path.exists(SESSION_FILE):
        print(
            f"\n❌ No se encontró '{SESSION_FILE}'.\n"
            "   Ejecuta primero 'guardar_sesion.py' para guardar tu sesión\n"
            "   de SharePoint y luego vuelve a correr este script."
        )
        return []

    print(f"\n✓ Iniciando Playwright con sesión guardada ({SESSION_FILE})...")
    
    # Lista para almacenar las OTs que cumplen con ≥3 imágenes
    ots_cumplen = []

    with sync_playwright() as p:
        browser = p.chromium.launch(
            headless=True,   # Sin ventana visible en producción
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

        # Página principal de SharePoint (búsqueda base)
        page = context.new_page()
        sharepoint_url = SHAREPOINT_BASE.replace("{OT}", "test")

        print(f"  → Cargando SharePoint: {sharepoint_url}")
        page.goto(sharepoint_url, wait_until="domcontentloaded", timeout=30_000)

        # Verificar que la sesión sigue activa (si redirecciona a login → avisar)
        if "login.microsoftonline.com" in page.url or "login.live.com" in page.url:
            print(
                "\n⚠  La sesión de Microsoft expiró.\n"
                "   Ejecuta 'guardar_sesion.py' para renovarla y vuelve a correr el bot."
            )
            browser.close()
            return ots_cumplen

        print("  ✓ Sesión SharePoint activa\n")
        print("=" * 80)
        print("🔄 INICIANDO BÚSQUEDA DE OTs EN SHAREPOINT")
        print("=" * 80)

        total_ots = len(ots)
        for indice, ot in enumerate(ots, start=1):
            _procesar_ot_pw(context, page, ot, destino_path, carpeta_temporal_imagenes, indice, total_ots, ots_cumplen)

        browser.close()
        
        # ════════════════════════════════════════════════════════════════
        # FINAL: Agregar TODAS las OTs que cumplieron a la hoja 'cruce'
        # ════════════════════════════════════════════════════════════════
        print("\n" + "=" * 80)
        print("📋 RESUMEN FINAL DE OTs CUMPLIDAS")
        print("=" * 80)
        
        if ots_cumplen:
            print(f"✅ OTs que CUMPLEN con ≥3 imágenes ({len(ots_cumplen)}):")
            for i, ot in enumerate(ots_cumplen, start=1):
                print(f"  {i}. {ot}")
            
            # Agregar todas las OTs cumplidas a la hoja 'cruce'
            cantidad_agregadas = agregar_ots_a_cruce(destino_path, ots_cumplen, "Entregado")
            print(f"\n✅ Se agregaron {cantidad_agregadas} OTs a la hoja 'cruce'")
        else:
            print("⚠ No hay OTs que cumplan con ≥3 imágenes")
        
        print("\n✅ Todos los OTs procesados con Playwright")
        return ots_cumplen


def _procesar_ot_pw(context, page, numero_ot, destino_path, carpeta_temporal_imagenes, indice_actual, total_ots, ots_cumplen):
    """
    Procesa una OT individual usando Playwright.
    Adaptado de buscar_ot_en_sharepoint para usar Playwright en lugar de Selenium.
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

        # Descargar el Google Docs como archivo Word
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
            if cantidad_imagenes >= 3:
                ots_cumplen.append(numero_ot)
                print(f"  ✅ OT {numero_ot} CUMPLE con {cantidad_imagenes} imágenes. Agregada a lista de cumplidas.")
            else:
                # Tiene informe pero menos de 3 fotos → no cumple
                print(f"  ⚠ [{indice_actual}/{total_ots}] OT {numero_ot} tiene {cantidad_imagenes} imagen/es (necesita ≥3). NO cumple.")

        else:
            # No tiene informe Word → no cumple
            print(f"  ⚠ [{indice_actual}/{total_ots}] No se encontró documento Word para OT {numero_ot}. NO cumple.")

    except Exception as e:
        print(f"❌ [{indice_actual}/{total_ots}] Error procesando OT {numero_ot} con Playwright: {e}")
        import traceback
        traceback.print_exc()


# ════════════════════════════════════════════════════════════════════════════
# CONFIGURACIÓN INICIAL Y EJECUCIÓN PRINCIPAL
# ════════════════════════════════════════════════════════════════════════════

# Configuración inicial
service = ChromeService(executable_path=r'C:\chromedriver-win64\chromedriver.exe')
driver = webdriver.Chrome(service=service)
driver.maximize_window()

# Datos de configuración
URL = "https://reportinggir.claro.com.co/ReportingGIR/loginpage"
NameUser = "38518871"
password = "Mt2M67,AG@"
correoPower = "38518871@claro.com.co"
passwordPower = "Mt2M67,AG@"

# Ruta del archivo destino
destino_path = os.path.join(BASE_DIR, "REPORTES TECNICOS ALIADOS Copia.xlsx")

# Ruta de la carpeta temporal para descargar documentos
carpeta_temporal_imagenes = r"D:\OneDrive - Comunicacion Celular S.A.- Comcel S.A\Escritorio\practicaauto\ots\imagenes"

try:
    # ── PASO 1: Login en GIR y descargar Base_fibra_procesada ────────────────
    print("=" * 60)
    print("PASO 1: Descargando Base_fibra_procesada")
    print("=" * 60)
    
    # Navegar a la URL
    driver.get(URL)
    time.sleep(2)

    NombreUsuario = WebDriverWait(driver, 10).until(
        EC.presence_of_element_located((By.ID, "emailOrUsername"))
    )
    NombreUsuario.clear()
    NombreUsuario.send_keys(NameUser)
    time.sleep(3)

    Password = WebDriverWait(driver, 10).until(
        EC.presence_of_element_located((By.ID, "password"))
    )
    Password.clear()
    Password.send_keys(password)
    time.sleep(5)

    buton_ingresar = WebDriverWait(driver, 10).until(
        EC.element_to_be_clickable((By.XPATH, "//button[normalize-space()='Iniciar Sesión']"))
    )
    buton_ingresar.click()
    print("✓ Inicio de sesión exitoso")
    time.sleep(5)

    extraer = WebDriverWait(driver, 20).until(
        EC.element_to_be_clickable((By.XPATH, "//button[@title='Exportes']"))
    )

    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", extraer)
    driver.execute_script("arguments[0].click();", extraer)
    print("✓ Botón 'Exportes' clickeado")
    time.sleep(3)

    fechaInicio = WebDriverWait(driver, 10).until(
        EC.presence_of_element_located((By.XPATH, "//div[contains(@class,'flex-1')][.//label[normalize-space()='Fecha inicio']]/div[contains(@class,'relative')]/input[@type='text']"))
    )

    fechaInicio.click()
    time.sleep(1)
    fechaInicio.clear()

    today = datetime.now()
    if today.weekday() == 0:  # Lunes
        fecha_inicio = (today - timedelta(days=3)).strftime("%d/%m/%Y")  # Viernes
    else:
        fecha_inicio = (today - timedelta(days=1)).strftime("%d/%m/%Y")  # Ayer

    fechaInicio.send_keys(fecha_inicio)
    time.sleep(3)

    seguimiento = WebDriverWait(driver, 10).until(
        EC.presence_of_element_located((By.XPATH, "//button[.//span[normalize-space()='Seguimiento']]"))
    )
    seguimiento.click()
    print("✓ Botón 'Seguimiento' clickeado")
    time.sleep(3)

    basefibra = WebDriverWait(driver, 10).until(
        EC.presence_of_element_located((By.XPATH, "//div[.//div[normalize-space()='Base_fibra procesada']]/button[@title='Exportar']"))
    )
    basefibra.click()
    print("✓ Botón 'Exportar Base Fibra' clickeado")
    time.sleep(15)

    fila = WebDriverWait(driver, 20).until(
        EC.presence_of_element_located(
            (By.XPATH, "//tr[.//td[normalize-space()='base_fibra_procesada']]")
        )
    )
    fecha_hora = fila.find_element(By.XPATH, "./td[2]").text.strip()
    print(f"✓ Fecha/hora encontrada: {fecha_hora}")

    descargar = WebDriverWait(driver, 20).until(
        EC.element_to_be_clickable(
            (By.XPATH, "//tr[.//td[normalize-space()='base_fibra_procesada']]//button[normalize-space()='Descargar']")
        )
    )

    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", descargar)
    time.sleep(1)
    driver.execute_script("window.scrollBy(0, -100);")
    time.sleep(1)
    driver.execute_script("arguments[0].click();", descargar)
    print("✓ Botón 'Descargar' clickeado")
    time.sleep(5)

    # Ordenar el archivo descargado
    primera_fila_pegada = None
    ultima_fila_pegada = None
    try:
        primera_fila_pegada, ultima_fila_pegada = sort_downloaded_basefibra()
    except Exception as e:
        print(f"⚠ Error al ordenar el archivo descargado: {e}")
    
    # ── PASO 2: Buscar OTs en SharePoint ────────────────────────────────────
    print("\n" + "=" * 60)
    print("PASO 2: Buscando OTs en SharePoint")
    print("=" * 60)
    
    try:
        # Extraer OTs desde la hoja 'OTs' del archivo destino
        lista_ots = extraer_ots_de_hoja_OTs(destino_path)
        
        if lista_ots:
            total_ots = len(lista_ots)
            print(f"\n🔍 Se encontraron {total_ots} OTs para buscar:")
            for i, ot in enumerate(lista_ots, start=1):
                print(f"  {i}. {ot}")
            
            # Procesar OTs con Playwright
            print(f"\n{'=' * 60}")
            
            if not os.path.exists(SESSION_FILE):
                print(
                    f"\n❌ No se encontró '{SESSION_FILE}'.\n"
                    "   Ejecuta primero 'guardar_sesion.py' para guardar tu sesión\n"
                    "   de SharePoint y luego vuelve a correr este script."
                )
            else:
                # Lista para almacenar las OTs que cumplen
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
                    
                    if "login.microsoftonline.com" in page.url or "login.live.com" in page.url:
                        print(
                            "\n⚠  La sesión de Microsoft expiró.\n"
                            "   Ejecuta 'guardar_sesion.py' para renovarla y vuelve a correr el bot."
                        )
                    else:
                        print("  ✓ Sesión SharePoint activa\n")
                        print("=" * 80)
                        print("🔄 INICIANDO BÚSQUEDA DE OTs EN SHAREPOINT")
                        print("=" * 80)
                        
                        # Procesar cada OT y guardar en memoria las que cumplen
                        for indice, numero_ot in enumerate(lista_ots, start=1):
                            cumple = buscar_ot_en_sharepoint(
                                page, context, numero_ot, destino_path, carpeta_temporal_imagenes, 
                                indice, total_ots, ots_cumplen
                            )
                            page.wait_for_timeout(2000)  # Pequeña pausa entre OTs
                        
                        print("\n" + "=" * 80)
                        print("📋 RESUMEN FINAL DE OTs CUMPLIDAS")
                        print("=" * 80)
                        
                        if ots_cumplen:
                            print(f"✅ OTs que CUMPLEN con ≥3 imágenes ({len(ots_cumplen)}):")
                            for i, ot in enumerate(ots_cumplen, start=1):
                                print(f"  {i}. {ot}")
                            
                            # ═══════════════════════════════════════════════════════
                            # FINAL: Agregar TODAS las OTs que cumplieron a 'cruce'
                            # ═══════════════════════════════════════════════════════
                            cantidad_agregadas = agregar_ots_a_cruce(destino_path, ots_cumplen, "Entregado")
                            print(f"\n✅ Se agregaron {cantidad_agregadas} OTs a la hoja 'cruce'")
                        else:
                            print("⚠ No hay OTs que cumplan con ≥3 imágenes")
                        
                        print("\n✅ Todos los OTs procesados con Playwright")
                    
                    browser.close()
        else:
            print(f"⚠ No se encontraron OTs para procesar en la hoja 'OTs'")
            
    except Exception as e:
        print(f"⚠ Error procesando OTs en SharePoint: {e}")
        import traceback
        traceback.print_exc()

except Exception as e:
    print("\n" + "=" * 60)
    print("❌ ERROR DURANTE LA EJECUCIÓN:")
    print("=" * 60)
    import traceback
    traceback.print_exc()

finally:
    if driver:
        print("\nCerrando navegador...")
        time.sleep(2)
        driver.quit()
        print("✓ Navegador cerrado")