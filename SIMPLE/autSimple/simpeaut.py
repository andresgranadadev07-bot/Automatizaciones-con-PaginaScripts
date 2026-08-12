import sys
import logging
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
import win32com.client as win32
import mysql.connector
import subprocess

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler("automatizacion.log", encoding="utf-8")
    ]
)
logger = logging.getLogger(__name__)


def sort_downloaded_basefibra():
    """Busca el archivo más reciente que comience con 'Base_fibra_procesada' en la
    carpeta de Descargas (el número al final es dinámico, ej: Base_fibra_procesada_12216).
    Luego:
      1. Lee TODOS los registros de la hoja 'Data' (equivale a Ctrl+A / seleccionar todo).
      2. Ordena los datos por la columna 'Date' (equivale a Data → Sort → Sort by: Date → OK).
      3. Aplica un filtro sobre la columna 'regional' dejando únicamente el valor "occidente".
      4. Si aparece un messagebox de advertencia, se ignora (pandas/openpyxl no lo muestra).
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
            # Detectar formato automáticamente sin ambigüedad para evitar el UserWarning
            sample = df["Date"].dropna().astype(str).iloc[0] if not df["Date"].dropna().empty else ""
            if ":" in sample and "-" in sample.split(" ")[0]:
                # Formato detectado: %Y-%m-%d %H:%M:%S
                df["Date"] = pd.to_datetime(df["Date"], format="%Y-%m-%d %H:%M:%S", errors="coerce")
            elif "/" in sample:
                df["Date"] = pd.to_datetime(df["Date"], dayfirst=True, errors="coerce")
            else:
                df["Date"] = pd.to_datetime(df["Date"], dayfirst=False, errors="coerce")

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
        # devolvemos la ruta y el dataframe ordenado para su posterior uso
        return filepath, df_sorted

    except KeyError:
        print("Error: No se encontró la columna 'Date' en la hoja 'Data'. "
              "Verifica el nombre exacto de la columna en el archivo.")
    except Exception as e:
        print(f"Error procesando el Excel: {e}")
    return None, None


def _run_macros_on_workbook(path, macro_names):
    """Abre el libro en Excel y ejecuta una lista de macros."""

    try:
        import time as _time
        import os as _os
        import win32com.client as _win32
    except ImportError:
        print("Aviso: no se pudo importar win32com, las macros no se ejecutarán")
        return

    excel = None
    wb = None

    try:
        # Limpiar caché de tipos generados de win32com para evitar el error
        # "module has no attribute 'CLSIDToClassMap'" causado por caché corrupta
        try:
            import win32com.client.gencache as _gencache
            import shutil as _shutil
            gen_py_path = _gencache.GetGeneratePath()
            if _os.path.isdir(gen_py_path):
                _shutil.rmtree(gen_py_path)
                _os.makedirs(gen_py_path, exist_ok=True)
        except Exception as _cache_err:
            print(f"Aviso: no se pudo limpiar caché de win32com: {_cache_err}")

        # crear instancia limpia de Excel
        excel = _win32.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        print("Abriendo workbook para ejecutar macros...")

        wb = excel.Workbooks.Open(path, UpdateLinks=False)

        workbook_name = _os.path.basename(path)

        _time.sleep(2)

        # ejecutar macros
        for macro in macro_names:
            try:
                macro_full = f"'{workbook_name}'!{macro}"
                print(f"Ejecutando macro: {macro_full}")

                excel.Application.Run(macro_full)

                _time.sleep(2)
                print(f"✓ Macro ejecutada: {macro}")

            except Exception as e:
                print(f"⚠ Error ejecutando macro '{macro}': {e}")

        wb.Save()
        _time.sleep(1)

        wb.Close(SaveChanges=True)
        print("✓ Workbook guardado y cerrado")

    except Exception as e:
        print(f"❌ Error crítico en ejecución de macros: {e}")

        if wb:
            try:
                wb.Close(SaveChanges=False)
            except:
                pass

    finally:
        if excel:
            try:
                excel.Quit()
            except:
                pass


def post_process_excel(sorted_filepath, df_sorted):

    import os
    import time
    import pandas as pd
    from openpyxl import load_workbook

    # ── RUTAS ACTUALIZADAS ───────────────────────────────────────────────────
    macro_path = r"D:\OneDrive - Comunicacion Celular S.A.- Comcel S.A\Escritorio\Macros base fibra_3 - copia.xlsm"
    inc_path   = r"D:\OneDrive - Comunicacion Celular S.A.- Comcel S.A\Escritorio\AutsAndres\SIMPLE\OTs\incidentes.xlsx"

    if not os.path.exists(macro_path):
        raise FileNotFoundError(f"No se encontró el archivo de macros en:\n  {macro_path}")

    if not os.path.exists(inc_path):
        raise FileNotFoundError(f"No se encontró el archivo de incidentes en:\n  {inc_path}")

    print(f"Macro encontrada en: {macro_path}")

    # ---------------------------------------------------
    # 1️⃣ Escribir dataframe en hoja WFM SIN BORRAR BOTONES
    # ---------------------------------------------------

    try:

        print("Copiando datos en hoja WFM...")

        wb = load_workbook(macro_path, keep_vba=True)

        if "WFM" not in wb.sheetnames:
            raise Exception("La hoja 'WFM' no existe en el archivo de macros")

        ws = wb["WFM"]

        # borrar solo datos (desde fila 2 hacia abajo)
        if ws.max_row > 1:
            ws.delete_rows(2, ws.max_row)

        # escribir encabezados
        for col_idx, column_name in enumerate(df_sorted.columns, 1):
            ws.cell(row=1, column=col_idx, value=column_name)

        # escribir datos
        for row_idx, row in enumerate(df_sorted.itertuples(index=False), start=2):
            for col_idx, value in enumerate(row, start=1):
                ws.cell(row=row_idx, column=col_idx, value=value)

        wb.save(macro_path)
        wb.close()

        print("✓ Datos copiados en hoja 'WFM' sin eliminar botones ni macros")

        time.sleep(2)

    except Exception as e:

        print(f"❌ Error escribiendo en el libro de macros: {e}")
        return

    # ---------------------------------------------------
    # 2️⃣ Ejecutar macros
    # ---------------------------------------------------

    print("\nEjecutando macros...")

    _run_macros_on_workbook(
        macro_path,
        [
            "Boton_Reducir_BD",
            "Tec_sin_iniciar",
            "Guardar_Historico"
        ]
    )

    # resto del proceso igual...


    # 3. leer historico y copiar filas de hoy
    try:
        df_hist = pd.read_excel(macro_path, sheet_name="HISTORICO")
    except Exception as e:
        print(f"Error leyendo hoja 'HISTORICO': {e}")
        return

    if df_hist.empty:
        print("La hoja 'historico' está vacía, nada que copiar.")
        return

    # suponer que la primera columna es la fecha
    date_col = df_hist.columns[0]
    df_hist[date_col] = pd.to_datetime(df_hist[date_col], dayfirst=True, errors="coerce")
    today = pd.to_datetime(datetime.now().date())
    mask = df_hist[date_col].dt.date == today.date()
    if not mask.any():
        print("No se encontró ninguna fila con la fecha de hoy en 'historico'.")
        return
    start_idx = mask.idxmax()
    # columnas B (índice 1) hasta S (índice 18 inclusive)
    df_subset = df_hist.iloc[start_idx:, 1:19]
    print(f"Copiando {len(df_subset)} filas desde historico (columnas B..S).")

    # escribir en archivo de incidentes
    try:
        from openpyxl import load_workbook

        wb_inc = load_workbook(inc_path)
        ws_inc = wb_inc.active
        # limpiar de fila 2 hasta el final
        max_row = ws_inc.max_row
        max_col = ws_inc.max_column

        print(f"Filas detectadas en el archivo antes de limpiar: {max_row}")

        if max_row >= 2:
            ws_inc.delete_rows(2, max_row - 1)
            print(f"✓ Datos eliminados correctamente desde la fila 2 hasta la {max_row}")
        else:
            print("No había datos para eliminar, solo existe el encabezado.")

        for r_idx, row in enumerate(df_subset.itertuples(index=False, name=None), start=2):
            for c_idx, value in enumerate(row, start=1):
                ws_inc.cell(row=r_idx, column=c_idx, value=value)
        wb_inc.save(inc_path)
        wb_inc.close()
        print("Datos historico pegados en libro de incidentes y guardado.")
    except Exception as e:
        print(f"Error actualizando libro de incidentes: {e}")


def verificar_y_procesar_mysql():

    print("\n" + "="*60)
    print("INICIANDO PROCESO MYSQL")
    print("="*60)

    try:

        conexion = mysql.connector.connect(
            host="10.108.34.32",
            port=33063,
            user="ccot",
            password="ccot",
            database="ccot"
        )

        cursor = conexion.cursor()

        print("✓ Conectado a MySQL")

        # -----------------------------------
        # 1️⃣ Verificar datos en la tabla
        # -----------------------------------

        cursor.execute("SELECT * FROM ccot.espejo")
        resultados = cursor.fetchall()

        if len(resultados) > 0:

            print(f"Se encontraron {len(resultados)} registros en espejo")

            print("Ejecutando TRUNCATE...")

            cursor.execute("TRUNCATE TABLE ccot.espejo")
            conexion.commit()

            print("✓ Tabla espejo limpiada")

        else:

            print("La tabla espejo está vacía, se continuará con el proceso.")

        cursor.close()
        conexion.close()

        # -----------------------------------
        # 2️⃣ Ejecutar subir_datos_tb_espejo.py
        # -----------------------------------

        print("\nEjecutando subir_datos_tb_espejo.py...")

        BASE_DIR = os.path.dirname(os.path.abspath(__file__))

        script1 = os.path.join(BASE_DIR, "..", "subir_datos", "subir_datos_tb_espejo.py")

        subprocess.run(
            ["python", script1],
            check=True
        )

        # -----------------------------------
        # 3️⃣ Ejecutar codigo_simple.py
        # -----------------------------------

        print("\nEjecutando codigo_simple.py...")
    
        script2 = os.path.join(BASE_DIR, "..", "backup", "codigo_simple.py")

        subprocess.run(
            ["python", script2],
            check=True
)

        print("✓ codigo_simple.py ejecutado")

        # -----------------------------------
        # 4️⃣ Verificar que se subieron datos
        # -----------------------------------

        conexion = mysql.connector.connect(
            host="10.108.34.32",
            port=33063,
            user="ccot",
            password="ccot",
            database="ccot"
        )

        cursor = conexion.cursor()

        cursor.execute("SELECT * FROM ccot.espejo")
        resultados = cursor.fetchall()

        if len(resultados) > 0:

            print(f"✓ Verificación exitosa: {len(resultados)} registros en espejo")

        else:

            print("⚠ No se encontraron datos en espejo después de la carga")

        cursor.close()
        conexion.close()

    except Exception as e:

        print("❌ Error en proceso MySQL:")
        print(e)


# ── CONFIGURACIÓN ────────────────────────────────────────────────────────────
URL      = "https://reportinggir.claro.com.co/ReportingGIR/loginpage"
NameUser = "38518871"
password = "Mt2M67,AG@"
correoPower = "38518871@claro.com.co"
passwordPower = "Mt2M67,AG@"

def _crear_driver():
    """Crea e inicializa el driver de Chrome."""
    service = ChromeService(executable_path=r'C:\chromedriver-win64\chromedriver.exe')
    options = webdriver.ChromeOptions()
    # options.add_argument("--headless")  # Descomentar para modo sin interfaz
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    driver = webdriver.Chrome(service=service, options=options)
    driver.maximize_window()
    return driver

def ejecutar_automatizacion():
    driver = None
    try:
        driver = _crear_driver()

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
        time.sleep(5)


        driver.execute_script("""
        var overlay = document.querySelector("div.fixed.inset-0");
        if (overlay){
            overlay.remove();
        }
        """)

        fechaInicio = WebDriverWait(driver, 20).until(
            EC.presence_of_element_located((By.XPATH, "//label[normalize-space()='Fecha inicio']/following::input[@placeholder='dd/mm/aaaa'][1]"))
        )

        # usar click con javascript para evitar bloqueos
        driver.execute_script("arguments[0].click();", fechaInicio)

        fechaInicio.clear()
        time.sleep(2)

        today = datetime.now()
        if today.weekday() == 0:  # Lunes
            fecha_inicio = (today - timedelta(days=3)).strftime("%d/%m/%Y")  # Viernes
        else:
            fecha_inicio = (today - timedelta(days=1)).strftime("%d/%m/%Y")  # Ayer

        time.sleep(2)
        fechaInicio.send_keys(fecha_inicio)
        time.sleep(2)

        print("✓ Fecha inicio configurada")
        time.sleep(2)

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

        descargar = WebDriverWait(driver, 30).until(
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

        # Ordenar el archivo descargado y ejecutar el post‑procesamiento
        try:
            filepath, df_sorted = sort_downloaded_basefibra()
            if filepath and df_sorted is not None:
                post_process_excel(filepath, df_sorted)
            else:
                print("No se pudo obtener el archivo ordenado, se salta el post‑procesamiento.")
        except Exception as e:
            print(f"⚠ Error al ordenar o procesar el archivo descargado: {e}")

        # --------------------------------------------------
        # PROCESO MYSQL + EJECUCIÓN DE OTROS SCRIPTS
        # --------------------------------------------------

        verificar_y_procesar_mysql()

    except Exception as e:
        print("\n" + "=" * 60)
        print("❌ ERROR DURANTE LA EJECUCIÓN:")
        print("=" * 60)
        import traceback
        traceback.print_exc()

    finally:
        if driver:
            try:
                driver.quit()
                print("✓ Chrome cerrado correctamente")
            except Exception:
                pass

if __name__ == "__main__":
    try:
        logger.info("\n")
        logger.info("╔" + "=" * 78 + "╗")
        logger.info("║" + " " * 10 + "AUTOMATIZACIÓN SIMPLE - CLARO OCCIDENTE" + " " * 29 + "║")
        logger.info("╚" + "=" * 78 + "╝")
        logger.info("\n")
        ejecutar_automatizacion()
    except KeyboardInterrupt:
        logger.info("\nPrograma interrumpido por el usuario")
        sys.exit(0)
    except Exception as e:
        logger.error(f"Error fatal: {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)