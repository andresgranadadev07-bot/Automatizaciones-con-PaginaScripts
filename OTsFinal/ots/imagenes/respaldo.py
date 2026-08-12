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
import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from docx import Document
import shutil
from playwright.sync_api import sync_playwright

# Constantes para Playwright
SESSION_FILE = "estado.json"
SHAREPOINT_BASE = "https://claromovilco.sharepoint.com/_layouts/15/sharepoint.aspx?q={OT}&v=%2Fsearch"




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


def extraer_ots_de_procesada(destino_path, primera_fila=None, ultima_fila=None, primero=False):
    """
    Extrae los números OT desde la hoja 'Procesada' (columna C).
    
    - Excluye OTs cuya celda ya está en VERDE (ya verificadas correctamente).
    - Incluye OTs sin color y OTs en ROJO (pendientes o fallidas anteriormente).
    
    Args:
        destino_path: ruta del archivo Excel
        primera_fila: fila inicial (índice pandas, basada en 0). Si es None y primero=False, se omite
        ultima_fila: fila final (índice pandas, basada en 0). Si es None y primero=False, se omite
        primero: si True, extrae todos los OTs sin considerar rango
    
    Returns:
        list: lista de OTs a procesar (sin los ya verdes)
    """
    from openpyxl.styles import PatternFill

    VERDE_RGB = "FF00B050"
    COL_OT_EXCEL = 3  # Columna C en Excel (1-based)

    try:
        # ── Leer colores directamente con openpyxl (pandas no lee colores) ───
        wb = load_workbook(destino_path)
        if "Procesada" not in wb.sheetnames:
            print("⚠ No se encontró la hoja 'Procesada'")
            return []

        ws = wb["Procesada"]

        # Construir mapa: OT → color ('verde', 'rojo', None)
        colores_por_ot = {}
        for fila in range(2, ws.max_row + 1):  # Fila 1 = encabezado
            celda = ws.cell(row=fila, column=COL_OT_EXCEL)
            valor = celda.value
            if valor is None:
                continue
            ot_str = str(valor).strip()
            if not ot_str:
                continue

            fill = celda.fill
            rgb = fill.fgColor.rgb if (fill and fill.fgColor and fill.fgColor.type == "rgb") else None

            if rgb == VERDE_RGB:
                colores_por_ot[ot_str] = "verde"
            elif rgb == "FFFF0000":
                colores_por_ot[ot_str] = "rojo"
            else:
                colores_por_ot[ot_str] = None  # Sin color → procesar

        # ── Obtener lista de OTs según rango ────────────────────────────────
        df_procesada = pd.read_excel(destino_path, sheet_name="Procesada")

        col_ot = None
        for col in df_procesada.columns:
            if 'ot' in str(col).lower():
                col_ot = col
                break

        if not col_ot:
            print("⚠ No se encontró columna 'OT' en la hoja 'Procesada'")
            return []

        if primero or (primera_fila is None or ultima_fila is None):
            ots_raw = df_procesada[col_ot].dropna().unique().tolist()
            print(f"✓ OTs candidatas en hoja 'Procesada': {len(ots_raw)}")
        else:
            df_rango = df_procesada.iloc[primera_fila:ultima_fila + 1]
            ots_raw = df_rango[col_ot].dropna().unique().tolist()
            print(f"✓ OTs candidatas en rango (filas {primera_fila}-{ultima_fila}): {len(ots_raw)}")

        # ── Filtrar: excluir verdes, incluir sin color y rojas ───────────────
        ots_a_procesar = []
        omitidas_verde = []
        incluidas_rojo = []

        for ot in ots_raw:
            ot_str = str(ot).strip()
            if not ot_str:
                continue
            color = colores_por_ot.get(ot_str)
            if color == "verde":
                omitidas_verde.append(ot_str)
            else:
                ots_a_procesar.append(ot_str)
                if color == "rojo":
                    incluidas_rojo.append(ot_str)

        if omitidas_verde:
            print(f"  🟢 {len(omitidas_verde)} OT/s omitidas (ya verdes): {omitidas_verde}")
        if incluidas_rojo:
            print(f"  🔴 {len(incluidas_rojo)} OT/s rojas que se reprocesarán: {incluidas_rojo}")
        print(f"  → Total OTs a procesar: {len(ots_a_procesar)}")

        return ots_a_procesar

    except Exception as e:
        print(f"⚠ Error extrayendo OTs: {e}")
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
    destino_path = r"C:\Users\38518871\OneDrive - Comunicacion Celular S.A.- Comcel S.A\Escritorio\TABLERO R3 REPORTES TECNICOS ALIADOS11PRUEBAS - copia.xlsx"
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


def _copy_data_with_pandas(df_source):
    """Alternativa con pandas cuando openpyxl no puede abrir el archivo."""
    try:
        df_destino = pd.read_excel(destino_path, sheet_name="Procesada")
        cols       = df_source.columns.tolist()[:65]
        df_copy    = df_source[cols].copy()
        df_combined = pd.concat([df_destino, df_copy], ignore_index=True, sort=False)

        with pd.ExcelWriter(destino_path, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
            df_combined.to_excel(writer, sheet_name="Procesada", index=False)

        print(f"  ✓ Datos pegados con pandas. Total filas: {len(df_combined)}")
    except Exception as e:
        print(f"❌ Error al copiar con pandas: {e}")
        import traceback; traceback.print_exc()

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


def descargar_google_docs_pw(page, context, numero_ot):
    """
    Descarga el Google Docs como archivo Word usando expect_download de Playwright.
    Guarda el archivo en C:/Users/38518871/Downloads con nombre que incluye el numero_ot.
    Retorna una tupla: (ruta_archivo_descargado, url_documento)
    """
    downloads = r"C:\Users\38518871\Downloads"
    url_documento = page.url  # valor por defecto
    archivo_destino = None
 
    try:
        print(f"  → Buscando documento Word para OT {numero_ot}...")
 
        # Esperar a que aparezcan resultados con "OT"
        try:
            page.wait_for_selector("li:has-text('OT')", timeout=15000)
        except Exception:
            print(f"  ⚠ No aparecieron resultados con 'OT' en la búsqueda")
            return None, url_documento
 
        lista_ots = page.query_selector_all("li:has-text('OT')")
        print(f"  → Se encontraron {len(lista_ots)} resultados con 'OT'")
 
        li_encontrado = None
        for li in lista_ots:
            if numero_ot in li.inner_text():
                li_encontrado = li
                print(f"  → Resultado para OT {numero_ot} encontrado")
                break
 
        if not li_encontrado:
            print(f"  ⚠ No se encontró ningún resultado para OT {numero_ot}")
            return None, url_documento

        # Verificar que el archivo sea un documento Word (DOCX) y no Excel
        article = li_encontrado.query_selector("article")
        if article:
            aria_label = article.get_attribute("aria-label") or ""
            if "DOCX" not in aria_label and "Archivo de Word" not in aria_label:
                print(f"  ⚠ El resultado para OT {numero_ot} no es un documento Word (es {aria_label}), saltando...")
                return None, url_documento
        else:
            print(f"  ⚠ No se pudo verificar el tipo de archivo para OT {numero_ot}, saltando...")
            return None, url_documento

        # Hacer clic en "Más opciones"
        boton_mas_opciones = li_encontrado.query_selector("button[aria-label='Más opciones']")
        if not boton_mas_opciones:
            # Intentar con aria-label en inglés por si la interfaz está en otro idioma
            boton_mas_opciones = li_encontrado.query_selector("button[aria-label='More options']")
 
        if not boton_mas_opciones:
            print(f"  ⚠ No se encontró botón 'Más opciones'")
            return None, url_documento
 
        boton_mas_opciones.click()
        print("  → Botón 'Más opciones' clickeado")
        page.wait_for_timeout(2000)
 
        # Usar expect_download para capturar la descarga correctamente
        print("  → Esperando inicio de descarga...")
        with page.expect_download(timeout=60000) as download_info:
            # Hacer clic en Descargar
            page.wait_for_selector("span:has-text('Descargar')", timeout=10000)
            page.click("span:has-text('Descargar')")
            print("  → Botón 'Descargar' clickeado")
 
        # Obtener el objeto de descarga
        download = download_info.value
        url_documento = page.url
        print(f"  → URL del documento: {url_documento}")
 
        # Nombre sugerido por el navegador (ej: "Informe OT4983447.docx")
        nombre_original = download.suggested_filename
        print(f"  → Nombre del archivo: {nombre_original}")
 
        # Guardar en Downloads con nombre que incluye el numero_ot para identificarlo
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

def buscar_ot_en_sharepoint(page, context, numero_ot, destino_path, carpeta_temporal_imagenes):
    """
    Busca una OT en SharePoint usando Playwright, descarga el Google Docs, lee imágenes y agrega a cruce si tiene ≥2 imágenes.
    
    Args:
        page: instancia de Playwright Page
        context: instancia de Playwright BrowserContext
        numero_ot: número de OT a buscar (ej: "OT4955502")
        destino_path: ruta del archivo Excel destino
        carpeta_temporal_imagenes: ruta de la carpeta temporal para descargar el documento
    
    Returns:
        tuple: (cantidad_imagenes, url_documento)
    """
    try:
        print(f"\n🔍 Buscando OT {numero_ot} en SharePoint...")

        # ── VERIFICAR COLOR PREVIO ──────────────────────────────────────────────
        # Si la celda ya está VERDE → ya fue verificada correctamente, saltar
        # Si está ROJA o sin color  → procesar normalmente
        color_previo = obtener_color_celda_ot(destino_path, numero_ot)
        if color_previo == "verde":
            print(f"  ✅ OT {numero_ot} ya tiene celda verde (verificada). Se omite.")
            return 0, None

        if color_previo == "rojo":
            print(f"  🔄 OT {numero_ot} tiene celda roja (falló antes). Se reprocesa.")
        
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
        # Descargar documento, contar imágenes, pintar y agregar a cruce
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
            print(f"✓ OT {numero_ot} - Imágenes encontradas en documento: {cantidad_imagenes}")
            
            # Si tiene ≥3 imágenes → cumple: agregar a cruce + pintar VERDE
            if cantidad_imagenes >= 3:
                agregar_ot_a_cruce(destino_path, numero_ot, "Entregado")
                pintar_celda_ot_procesada(destino_path, numero_ot, "verde")
            else:
                # Tiene informe pero menos de 3 fotos → no cumple → pintar ROJO
                print(f"  ⚠ OT {numero_ot} tiene {cantidad_imagenes} imagen/es (necesita ≥3). No se agrega a cruce.")
                pintar_celda_ot_procesada(destino_path, numero_ot, "rojo")
            
        else:
            # No tiene informe Word → no cumple → pintar ROJO
            print(f"  ⚠ No se encontró documento Word para OT {numero_ot}. Celda marcada en rojo.")
            pintar_celda_ot_procesada(destino_path, numero_ot, "rojo")
            cantidad_imagenes = 0
        
        return cantidad_imagenes, url_documento
        
    except Exception as e:
        print(f"❌ Error buscando OT en SharePoint: {e}")
        import traceback
        traceback.print_exc()
        return 0, None


def agregar_ot_a_cruce(destino_path, numero_ot, estado="Entregado"):
    """
    Agrega una OT a la hoja "cruce" del archivo Excel con el estado especificado.
    
    Args:
        destino_path: ruta del archivo Excel
        numero_ot: número de OT a agregar
        estado: estado a poner en la columna ESTADO (por defecto "Entregado")
    """
    try:
        print(f"\n📝 Agregando OT {numero_ot} a la hoja 'cruce'...")
        
        # Cargar el archivo
        wb = load_workbook(destino_path)
        
        # Validar que la hoja 'cruce' existe
        if "cruce" not in wb.sheetnames:
            print(f"❌ Error: No se encontró la hoja 'cruce'")
            return False
        
        ws = wb["cruce"]
        
        # Encontrar la última fila REAL con datos
        ultima_fila = obtener_ultima_fila_real(ws)
        nueva_fila = ultima_fila + 1
        
        print(f"  → Última fila: {ultima_fila}, nueva fila: {nueva_fila}")
        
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
            return False
        
        # Agregar los datos
        ws.cell(row=nueva_fila, column=col_ot).value = numero_ot
        ws.cell(row=nueva_fila, column=col_estado).value = estado
        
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
                nuevo_ref = f"{col_ini}{fila_ini}:{col_fin}{nueva_fila}"
                tabla_objetivo.ref = nuevo_ref
                print(f"  → Tabla '{nombre_objetivo}' expandida: {ref_actual} → {nuevo_ref}")
        else:
            print(f"  ⚠ No se encontró tabla con columnas OT y ESTADO para expandir")
        
        # Guardar el archivo
        wb.save(destino_path)
        print(f"✓ OT {numero_ot} agregada a la hoja 'cruce' con estado '{estado}'")
        
        return True
        
    except Exception as e:
        print(f"❌ Error agregando OT a cruce: {e}")
        import traceback
        traceback.print_exc()
        return False

def pintar_celda_ot_procesada(destino_path, numero_ot, color):
    """
    Pinta la celda de la columna OT (columna C) en la hoja 'Procesada'
    para la fila que coincida con numero_ot.

    Args:
        destino_path: ruta del archivo Excel
        numero_ot: número de OT a buscar en columna C
        color: 'verde' o 'rojo'
    """
    from openpyxl.styles import PatternFill

    VERDE = PatternFill(start_color="00B050", end_color="00B050", fill_type="solid")  # Verde Excel estándar
    ROJO  = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")  # Rojo puro

    fill = VERDE if color == "verde" else ROJO

    try:
        wb = load_workbook(destino_path)
        if "Procesada" not in wb.sheetnames:
            print(f"❌ No se encontró la hoja 'Procesada' para pintar celda")
            return

        ws = wb["Procesada"]

        # Columna C = 3 (OT)
        COL_OT = 3

        pintadas = 0
        for fila in range(2, ws.max_row + 1):  # Fila 1 es encabezado
            valor = ws.cell(row=fila, column=COL_OT).value
            if valor is not None and str(valor).strip() == str(numero_ot).strip():
                ws.cell(row=fila, column=COL_OT).fill = fill
                pintadas += 1

        if pintadas:
            wb.save(destino_path)
            icono = "🟢" if color == "verde" else "🔴"
            print(f"  {icono} Celda OT {numero_ot} pintada de {color} ({pintadas} fila/s)")
        else:
            print(f"  ⚠ No se encontró OT {numero_ot} en columna C de 'Procesada' para pintar")

    except Exception as e:
        print(f"❌ Error pintando celda OT {numero_ot}: {e}")
        import traceback
        traceback.print_exc()


def obtener_color_celda_ot(destino_path, numero_ot):
    """
    Devuelve el color de fondo de la celda OT en la hoja 'Procesada' (columna C).

    Returns:
        'verde'  → ya procesada correctamente, NO reprocesar
        'rojo'   → procesada pero falló, SÍ reprocesar
        None     → sin color, SÍ procesar
    """
    VERDE_RGB = "FF00B050"
    ROJO_RGB  = "FFFF0000"

    try:
        wb = load_workbook(destino_path)
        if "Procesada" not in wb.sheetnames:
            return None

        ws = wb["Procesada"]
        COL_OT = 3

        for fila in range(2, ws.max_row + 1):
            valor = ws.cell(row=fila, column=COL_OT).value
            if valor is not None and str(valor).strip() == str(numero_ot).strip():
                fill = ws.cell(row=fila, column=COL_OT).fill
                if fill and fill.fgColor:
                    rgb = fill.fgColor.rgb if fill.fgColor.type == "rgb" else None
                    if rgb == VERDE_RGB:
                        return "verde"
                    elif rgb == ROJO_RGB:
                        return "rojo"
                return None  # Sin color especial

        return None  # OT no encontrada

    except Exception as e:
        print(f"⚠ Error leyendo color de OT {numero_ot}: {e}")
        return None


def procesar_ots_con_playwright(ots, destino_path, carpeta_temporal_imagenes):
    """
    Usa Playwright con la sesión guardada en SESSION_FILE para:
    - Buscar cada OT en SharePoint.
    - Detectar link a Google Docs en los resultados.
    - Contar imágenes reales dentro del documento.
    - Si hay ≥ 2 fotos → agregar OT a hoja 'cruce'.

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
        return

    print(f"\n✓ Iniciando Playwright con sesión guardada ({SESSION_FILE})...")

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
            return

        print("  ✓ Sesión SharePoint activa\n")

        for ot in ots:
            _procesar_ot_pw(context, page, ot, destino_path, carpeta_temporal_imagenes)

        browser.close()
        print("\n✅ Todos los OTs procesados con Playwright")


def _procesar_ot_pw(context, page, numero_ot, destino_path, carpeta_temporal_imagenes):
    """
    Procesa una OT individual usando Playwright.
    Adaptado de buscar_ot_en_sharepoint para usar Playwright en lugar de Selenium.
    """
    try:
        print(f"\n🔍 Buscando OT {numero_ot} en SharePoint...")

        # ── VERIFICAR COLOR PREVIO ──────────────────────────────────────────────
        color_previo = obtener_color_celda_ot(destino_path, numero_ot)
        if color_previo == "verde":
            print(f"  ✅ OT {numero_ot} ya tiene celda verde (verificada). Se omite.")
            return
        if color_previo == "rojo":
            print(f"  🔄 OT {numero_ot} tiene celda roja (falló antes). Se reprocesa.")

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
            print(f"✓ OT {numero_ot} - Imágenes encontradas en documento: {cantidad_imagenes}")

            # Si tiene ≥3 imágenes → cumple: agregar a cruce + pintar VERDE
            if cantidad_imagenes >= 3:
                agregar_ot_a_cruce(destino_path, numero_ot, "Entregado")
                pintar_celda_ot_procesada(destino_path, numero_ot, "verde")
            else:
                # Tiene informe pero menos de 3 fotos → no cumple → pintar ROJO
                print(f"  ⚠ OT {numero_ot} tiene {cantidad_imagenes} imagen/es (necesita ≥3). No se agrega a cruce.")
                pintar_celda_ot_procesada(destino_path, numero_ot, "rojo")

        else:
            # No tiene informe Word → no cumple → pintar ROJO
            print(f"  ⚠ No se encontró documento Word para OT {numero_ot}. Celda marcada en rojo.")
            pintar_celda_ot_procesada(destino_path, numero_ot, "rojo")

    except Exception as e:
        print(f"❌ Error procesando OT {numero_ot} con Playwright: {e}")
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
destino_path = r"C:\Users\38518871\OneDrive - Comunicacion Celular S.A.- Comcel S.A\Escritorio\TABLERO R3 REPORTES TECNICOS ALIADOS11PRUEBAS - copia.xlsx"

# Ruta de la carpeta temporal para descargar documentos
carpeta_temporal_imagenes = r"C:\Users\38518871\OneDrive - Comunicacion Celular S.A.- Comcel S.A\Escritorio\practicaauto\ots\imagenes"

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
        fecha_inicio = (today - timedelta(days=3)).strftime("%d/%m/%Y")  # Ayer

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
        # Validar que se pegaron datos correctamente
        if primera_fila_pegada is None or ultima_fila_pegada is None:
            print(f"⚠ No se obtuvieron las filas pegadas, intentando extraer todos los OTs de 'Procesada'")
            lista_ots = extraer_ots_de_procesada(destino_path, primero=True)
        else:
            # Extraer OTs de la hoja Procesada que se acaban de pegar
            lista_ots = extraer_ots_de_procesada(destino_path, primera_fila_pegada, ultima_fila_pegada)
        
        if lista_ots:
            print(f"\n🔍 Se encontraron {len(lista_ots)} OTs para buscar:")
            for ot in lista_ots:
                print(f"  - {ot}")
            
            # Procesar OTs con Playwright
            print(f"\n{'=' * 60}")
            
            if not os.path.exists(SESSION_FILE):
                print(
                    f"\n❌ No se encontró '{SESSION_FILE}'.\n"
                    "   Ejecuta primero 'guardar_sesion.py' para guardar tu sesión\n"
                    "   de SharePoint y luego vuelve a correr este script."
                )
            else:
                print(f"\n✓ Iniciando Playwright con sesión guardada ({SESSION_FILE})...")
                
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
                    else:
                        print("  ✓ Sesión SharePoint activa\n")
                        
                        for numero_ot in lista_ots:
                            print(f"\n📍 Procesando OT: {numero_ot}")
                            cantidad_imagenes, url_documento = buscar_ot_en_sharepoint(
                                page, context, numero_ot, destino_path, carpeta_temporal_imagenes
                            )
                            page.wait_for_timeout(2000)  # Pequeña pausa entre OTs
                        
                        print("\n✅ Todos los OTs procesados con Playwright")
                    
                    browser.close()
        else:
            print(f"⚠ No se encontraron OTs para procesar en la hoja 'Procesada'")
            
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