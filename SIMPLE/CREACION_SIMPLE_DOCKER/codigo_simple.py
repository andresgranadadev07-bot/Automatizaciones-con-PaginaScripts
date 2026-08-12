import os
import time
import math
import logging
import re
import traceback
import pandas as pd
from sqlalchemy import create_engine, text
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.edge.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, NoSuchElementException
from selenium.webdriver.edge.service import Service
from colorama import Fore, Style, init
import numpy as np
from typing import Optional
import schedule #*
from dotenv import load_dotenv
import tempfile #*



load_dotenv()    

init(autoreset=True)
class ColoredFormatter(logging.Formatter):
    COLORS = {
        logging.DEBUG: Fore.CYAN,
        logging.INFO: Fore.GREEN,
        logging.WARNING: Fore.YELLOW,
        logging.ERROR: Fore.RED,
        logging.CRITICAL: Fore.RED + Style.BRIGHT,
    }
    def format(self, record):
        color = self.COLORS.get(record.levelno, Fore.WHITE)
        message = super().format(record)
        return color + message

def setup_logging():
    logger = logging.getLogger()
    logger.setLevel(logging.INFO)
    console_handler = logging.StreamHandler()
    console_handler.setLevel(logging.INFO)
    formatter = ColoredFormatter('%(asctime)s - %(levelname)s - %(message)s')
    console_handler.setFormatter(formatter)
    logger.addHandler(console_handler)

setup_logging()

#------------------------------------------------------------------ Produccion
usuario_mysql = os.getenv("DB_USER", "ccot")
pass_mysql = os.getenv("DB_PASSWORD", "ccot")
host_mysql = os.getenv("DB_HOST", "10.108.34.32")
puerto_mysql = os.getenv("DB_PORT", "33063")
db_mysql = os.getenv("DB_NAME", "ccot")
#------------------------------------------------------------------ local
# usuario_mysql = os.getenv("DB_USER", "root")
# pass_mysql = os.getenv("DB_PASSWORD", "")
# host_mysql = os.getenv("DB_HOST", "127.0.0.1")  
# puerto_mysql = os.getenv("DB_PORT", "3306")
# db_mysql = os.getenv("DB_NAME", "ccot")

#----------------------------------------------------------
engine = create_engine(f"mysql+pymysql://{usuario_mysql}:{pass_mysql}@{host_mysql}:{puerto_mysql}/{db_mysql}")

edge_options = Options()
edge_options.add_argument("--headless")
edge_options.add_argument("--disable-gpu")
edge_options.add_argument("--no-sandbox")
edge_options.add_argument("--disable-dev-shm-usage")
edge_options.add_argument("--remote-debugging-port=9222")
edge_options.add_argument("--incognito")  # Modo incógnito
edge_options.add_argument("--disable-cache")  # Deshabilita caché
edge_options.add_argument("--log-level=3")
edge_options.add_argument("--disable-software-rasterizer")
edge_options.add_experimental_option('excludeSwitches', ['enable-logging'])
#-------------------------------------------------------------------------------------------
def verificar_y_clickear_elemento(driver):
    xpath = "/html/body/div[5]/div[2]/div[2]/span/button[2]"
    try:
        elemento = WebDriverWait(driver, 5).until(EC.presence_of_element_located((By.XPATH, xpath)))
        elemento.click()
        logging.info("Elemento encontrado y clickeado. Esperando a que la página se cargue...")
        time.sleep(3)
    except (TimeoutException, NoSuchElementException):
        pass

def obtener_base_datos(engine) -> Optional[pd.DataFrame]:
    logging.info("Obteniendo datos desde la base de datos...")
    try:
        query = """
        SELECT
            esp.`Fecha de creación`,
            esp.`Orden de trabajo`,
            esp.`OT WFM`,
            esp.Descripción,
            esp.`Tipo de trabajo`,
            esp.`Ciudad / Municipio`,
            esp.Aliado,
            UCASE(esp.Prioridad) AS Prioridad,
            UCASE(fa.familia) AS Tipo,
            esp.`Articulo de configuración`,
            esp.Estado,
            UCASE(IF(om.Segmento IS NULL, "VALIDAR SEGMENTO", om.Segmento)) AS Segmento
        FROM
            ccot.espejo esp
        LEFT JOIN
            ccot.familias fa
        ON
            esp.`Ruta de clasificación` = fa.`clasificación`
        LEFT JOIN
            ccot.`clasificacion_o&m` om
        ON
            esp.`Ruta de clasificación` = om.Clasificacion ;
        """
        df_obt_bd = pd.read_sql_query(query, engine)
        if df_obt_bd.empty:
            return None
        logging.info("Datos obtenidos correctamente desde la base de datos.")
        return df_obt_bd
    except Exception as e:
        logging.error(f"Error en obtener_base_datos: {str(e)}")
        return None

def limpiar_texto(texto):
    return texto.translate(str.maketrans('', '', '()'))

def extraer_dato(plantilla, patron):
    if not plantilla:
        logging.warning(f"Plantilla vacía o None. Patrón: {patron}")
        return ""
    match = re.search(patron, plantilla, re.IGNORECASE | re.MULTILINE)
    if not match:
        logging.warning(f"No se encontró coincidencia para el patrón: {patron}")
        return ""
    return match.group(1).strip() if match.group(1) else ""

def extraer_datos(plantilla, driver):
    datos = {
        'Nombre del Cliente': "",
        'Subsegmento': "",
        'Puerto': "",
        'Contacto': "",
        'Permisos Especiales': "",
        'Código de Servicio': "",
        'Nodo_Plantilla': ""
    }

    if not plantilla:
        logging.warning("La plantilla está vacía o es None.")
        return datos

    patrones = {        
        'Nombre del Cliente': r'(?:EMPRESA|Empresa|NOMBRE|NOMBRE DE CLIENTE|Nombre Cliente|Nombre del cliente):\s*([^\n,]+)',        
        'Subsegmento': r'(?:SUBSEGMENTO|Subsegmento):\s*(.*?)(?:,|$)',
        'Puerto': r'(?:PUERTO|Puerto|Puerto PON):\s*(.*?)(?:,|$)',
        'Contacto': r'(?:TELÉFONO CONTACTO CLIENTE|Teléfono de contacto|Contacto del cliente|Teléfono|CONTACTO CLIENTE):\s*\(?([^\),]+)\)?(?:,|$)',
        'Permisos Especiales': r'(?:PERMISOS ESPECIALES|Permisos especiales):\s*\(?([^\),]+)\)?(?:,|$)',
        'Código de Servicio': r'(?:CODIGO DE SERVICIO|CODIGO DE ENLACE|Código de servicio|CODIGO|CODIGO DE SERVICIO ACTUAL|OT/LLS):\s*(.*?)(?:,|$)',
        'Nodo_Plantilla': r'(?:NODO|Nodo/Troncal|TRONCAL):\s*([A-Z0-9\-]+)(?:,|$)',
    }

    titulo_plantilla_xpath = "//input[@id='mad3161b5-tb2']"
    try:
        WebDriverWait(driver, 14).until(EC.presence_of_element_located((By.XPATH, titulo_plantilla_xpath)))
        titulo_plantilla = driver.find_element(By.XPATH, titulo_plantilla_xpath).get_attribute('value')
    except Exception as e:
        logging.error(f"Error al extraer el título de la plantilla: {e}")
        titulo_plantilla = ""

    datos = {key: extraer_dato(plantilla, patron) for key, patron in patrones.items()}
    datos['Titulo plantilla'] = titulo_plantilla

    if not datos['Código de Servicio']:
        datos['Código de Servicio'] = extraer_dato(plantilla, r'CODIGO DE SERVICIO|CODIGO DE ENLACE|Código de servicio|CODIGO|CODIGO DE SERVICIO ACTUAL. *?:\s*(.*?)(?:,|$)')
    if not datos['Contacto']:
        datos['Contacto'] = extraer_dato(plantilla, r'(?:CONTACTO DE QUIEN REPORTA|Teléfono de contacto|Contacto del cliente|Teléfono|Celular Cliente|Numero|CONTACTO CLIENTE):\s*\(?([^\),]+)\)?(?:,|$)')
    return datos

def navegar_a_seguimiento_ot(driver):
    seguimiento_ot_xpath = "//a[@id='FavoriteApp_WOTRACK']"
    try:
        seguimiento_ot_element = WebDriverWait(driver, 40).until(EC.element_to_be_clickable((By.XPATH, seguimiento_ot_xpath)))  
        seguimiento_ot_element.click()
        time.sleep(3)
    except Exception as e:
        logging.error(f"Error al navegar a Seguimiento de órdenes de trabajo: {e}")

def buscar_ot(driver, ot, max_intentos=2):
    caja_busqueda_xpath = "//input[@id='quicksearch']"
    boton_buscar_xpath = "//input[@id='quicksearchQSImage']"
    
    intentos = 0
    while intentos < max_intentos:
        try:
            WebDriverWait(driver, 30).until(EC.invisibility_of_element_located((By.ID, "longdesc_dialog-dialog_inner_dialogwait")))
            caja_busqueda_element = WebDriverWait(driver, 30).until(EC.presence_of_element_located((By.XPATH, caja_busqueda_xpath)))
            caja_busqueda_element.clear()
            caja_busqueda_element.click()
            caja_busqueda_element.send_keys(ot)
            boton_buscar_element = WebDriverWait(driver, 30).until(EC.element_to_be_clickable((By.XPATH, boton_buscar_xpath)))  
            boton_buscar_element.click()
            esperar_carga_pagina(driver)
            return
        except Exception as e:
            logging.error(f"Error al buscar OT {ot} (Intento {intentos + 1}/{max_intentos}): {e}")
            intentos += 1
            if intentos < max_intentos:
                logging.info(f"Reintentando búsqueda de OT {ot} (Intento {intentos + 1}/{max_intentos})")
                time.sleep(3)
            else:
                logging.error(f"No se pudo buscar la OT {ot} después de {max_intentos} intentos.")

def extraer_datos_adicionales(driver):
    xpaths = {
        'Horario': "//input[@id='m44e3632e-tb']",
        'Dirección': "//input[@id='m3e66b7d1-tb']",
        'Tipo Puerto': "//input[@id='m7ceea9f6-tb']",
        'Conveniente': "//input[@id='m5d8ee5f7-tb']",
        'Fecha': "//input[@id='m8aa96eed-tb']",
        'Articulo' : "//input[@id='m42f9379b-tb']",
        'Prioridad' : "//input[@id='m950e5295-tb']",
        'Ciudad' : "//input[@id='me69ba64-tb']",
        'Titulo plantilla' : "//input[@id='mad3161b5-tb2']",
    } 
    datos = {}
    for key, xpath in xpaths.items():
        try:
            element = WebDriverWait(driver, 12).until(EC.presence_of_element_located((By.XPATH, xpath)))
            datos[key] = element.get_attribute('value')
        except TimeoutException:
            logging.warning(f"No se encontró el elemento para {key}. Asignando valor vacío.")
            datos[key] = ""
        except Exception as e:
            logging.error(f"Error inesperado al extraer {key}: {e}")
            datos[key] = ""
    return datos

def extraer_plantilla(driver):
    icono_xpath = "//img[@id='mad3161b5-img2']"
    iframe_xpath = "//iframe[@id='ma6499a9c-rte_iframe']"
    contenido_xpath = "/html/body"
    
    try:
        icono_element = WebDriverWait(driver, 20).until(
            EC.element_to_be_clickable((By.XPATH, icono_xpath)))
        icono_element.click()
        logging.info("Icono de la plantilla clickeado correctamente.")
        
        WebDriverWait(driver, 20).until(
            EC.frame_to_be_available_and_switch_to_it((By.XPATH, iframe_xpath)))
        
        contenido_element = WebDriverWait(driver, 20).until(
            EC.presence_of_element_located((By.XPATH, contenido_xpath)))
        plantilla = limpiar_texto(contenido_element.text)
        
        driver.switch_to.default_content()
        
        aceptar_button_xpath = "//button[@id='m74031266-pb']"
        aceptar_button_element = WebDriverWait(driver, 7).until(
            EC.element_to_be_clickable((By.XPATH, aceptar_button_xpath)))
        aceptar_button_element.click()

        if not plantilla:
            logging.warning("La plantilla está vacía.")
            return ""
        
        logging.info("Plantilla extraída correctamente.")
        return plantilla

    except Exception as e:
        logging.error(f"Error al extraer la plantilla: {e}")
        return ""

def extraer_coordenadas(driver, max_intentos=2, tiempo_espera=20):
    pestaña_coord_xpath = "//a[@id='m787fcad5-tab_anchor']"
    pestaña_seguimiento_xpath = "//a[@id='mbf28cd64-tab_anchor']"
    latitud_xpath = "//input[@id='m212f2ca9-tb']"
    longitud_xpath = "//input[@id='mc84c899c-tb']"

    for intento in range(max_intentos):
        try:
            logging.info(f"Intento {intento + 1} de extraer coordenadas")
            WebDriverWait(driver, tiempo_espera).until(
                EC.invisibility_of_element_located((By.ID, "longdesc_dialog-dialog_inner_dialogwait"))
            )

            pestaña_coord = WebDriverWait(driver, tiempo_espera).until(
                EC.presence_of_element_located((By.XPATH, pestaña_coord_xpath))
            )
            driver.execute_script("arguments[0].scrollIntoView();", pestaña_coord)
            pestaña_coord.click()
            logging.info("Clic exitoso en la pestaña de coordenadas")
            time.sleep(3)

            latitud = WebDriverWait(driver, tiempo_espera).until(
                EC.presence_of_element_located((By.XPATH, latitud_xpath))
            ).get_attribute('value').replace(',', '.')

            longitud = WebDriverWait(driver, tiempo_espera).until(
                EC.presence_of_element_located((By.XPATH, longitud_xpath))
            ).get_attribute('value').replace(',', '.')

            if not latitud or not longitud:
                logging.info("Coordenadas no encontradas")
                WebDriverWait(driver, tiempo_espera).until(
                EC.element_to_be_clickable((By.XPATH, pestaña_seguimiento_xpath))
                ).click()
                return None, None

            logging.info(f"Coordenadas extraídas: Lat={latitud}, Lon={longitud}")
            WebDriverWait(driver, tiempo_espera).until(
                EC.element_to_be_clickable((By.XPATH, pestaña_seguimiento_xpath))
            ).click()

            return latitud, longitud

        except Exception as e:
            logging.warning(f"Intento {intento + 1} fallido al extraer coordenadas: {str(e)}")
            if intento == max_intentos - 1:
                logging.error(f"Error al extraer coordenadas después de {max_intentos} intentos: {str(e)}")
            else:
                time.sleep(3)
                driver.refresh()

    return None, None

def haversine(lat1, lon1, lat2, lon2):
    R = 6371  # Radio de la Tierra en km
    dlat = math.radians(lat2 - lat1)
    dlon = math.radians(lon2 - lon1)
    a = math.sin(dlat / 2) * math.sin(dlat / 2) + math.cos(math.radians(lat1)) * math.cos(math.radians(lat2)) * math.sin(dlon / 2) * math.sin(dlon / 2)
    c = 2 * math.atan2(math.sqrt(a), math.sqrt(1 - a))
    distancia = R * c
    return distancia

def obtener_coordenadas_nodos() -> pd.DataFrame:
    try:
        engine = create_engine(f"mysql+pymysql://{usuario_mysql}:{pass_mysql}@{host_mysql}:{puerto_mysql}/{db_mysql}")
        query = "SELECT Nodo, Latitud, Longitud FROM coordenadas_nodos"
        df_coordenadas = pd.read_sql(query, engine)
        engine.dispose()
        return df_coordenadas
    except Exception as e:
        logging.error(f"Error al obtener coordenadas de la base de datos: {str(e)}")
        return pd.DataFrame()

def procesar_ot(driver, ot, segmento, coordenadas_nodos, tiempo_espera=20):
    datos = {}
    logging.info(f"Procesando OT: {ot}, Segmento: {segmento}")
    pestaña_seguimiento_xpath = "//a[@id='mbf28cd64-tab_anchor']"

    try:
        WebDriverWait(driver, 20).until(EC.presence_of_element_located((By.XPATH, "//body")))

        plantilla = extraer_plantilla(driver)
        if plantilla:
            datos_plantilla = extraer_datos(plantilla, driver)
            datos.update(datos_plantilla)
        else:
            logging.warning(f"No se pudo extraer la plantilla para la OT {ot}.")
        
        try:
            latitud, longitud = extraer_coordenadas(driver)
            datos['Latitud'] = latitud
            datos['Longitud'] = longitud

            if latitud and longitud:
                nodo_mas_cercano = encontrar_nodo_mas_cercano(latitud, longitud, coordenadas_nodos)
                datos['Nodo_Mas_Cercano'] = nodo_mas_cercano
            else:
                datos['Nodo_Mas_Cercano'] = ""
        except Exception as e:
            logging.error(f"Error al extraer coordenadas: {e}")
            datos['Latitud'] = None
            datos['Longitud'] = None
            datos['Nodo_Mas_Cercano'] = "Error al calcular nodo cercano"

        try:
            datos_adicionales = extraer_datos_adicionales(driver)
            datos.update(datos_adicionales)
        except Exception as e:
            logging.error(f"Error al extraer datos adicionales: {e}")
            datos_adicionales = {}

        try:
            WebDriverWait(driver, tiempo_espera).until(
                EC.element_to_be_clickable((By.XPATH, pestaña_seguimiento_xpath))
            ).click()

            prioridad_xpath = "//input[@id='m950e5295-tb']"
            prioridad_element = WebDriverWait(driver, 20).until(
                EC.presence_of_element_located((By.XPATH, prioridad_xpath))
            )
            prioridad = prioridad_element.get_attribute('value')
            datos['Prioridad'] = prioridad
        except TimeoutException:
            logging.warning(f"No se pudo encontrar el campo de prioridad para la OT {ot}.")
            datos['Prioridad'] = "No disponible"
        except Exception as e:
            logging.error(f"Error al extraer la prioridad: {e}")
            datos['Prioridad'] = "No disponible"

        datos['Segmento'] = segmento

    except Exception as e:
        logging.error(f"Error inesperado al procesar OT {ot}: {e}")
        logging.error(traceback.format_exc())

    logging.info(f"Datos procesados para OT {ot}: {datos}")
    return datos

def encontrar_nodo_mas_cercano(latitud, longitud, coordenadas_nodos):
    def clean_and_convert(coord):
        if coord is None or coord == '':
            return None
        try:
            coord = str(coord).replace(',', '.')
            coord = ''.join(c for c in coord if c.isdigit() or c in ['.', '-'])
            return float(coord)
        except ValueError:
            return None

    if latitud and longitud:
        lat_ot = clean_and_convert(latitud)
        lon_ot = clean_and_convert(longitud)
        if lat_ot is None or lon_ot is None:
            logging.error(f"Coordenadas inválidas: Latitud={latitud}, Longitud={longitud}")
            return "Coordenadas inválidas"
    else:
        logging.error("No se proporcionaron coordenadas")
        return ""

    if coordenadas_nodos.empty: 
        logging.error("No se encontraron coordenadas de nodos en la base de datos.")
        return "No se encontraron nodos válidos"

    lats_nodos = np.array([clean_and_convert(row['Latitud']) for _, row in coordenadas_nodos.iterrows()])
    lons_nodos = np.array([clean_and_convert(row['Longitud']) for _, row in coordenadas_nodos.iterrows()])

    valid_indices = ~np.isnan(lats_nodos) & ~np.isnan(lons_nodos)
    lats_nodos = lats_nodos[valid_indices]
    lons_nodos = lons_nodos[valid_indices]
    nodos_validos = coordenadas_nodos[valid_indices]

    if len(lats_nodos) == 0:
        logging.error("No se pudo calcular distancias con ningún nodo")
        return "No se encontraron nodos válidos"

    dlat = np.radians(lats_nodos - lat_ot)
    dlon = np.radians(lons_nodos - lon_ot)
    a = np.sin(dlat / 2) ** 2 + np.cos(np.radians(lat_ot)) * np.cos(np.radians(lats_nodos)) * np.sin(dlon / 2) ** 2
    c = 2 * np.arctan2(np.sqrt(a), np.sqrt(1 - a))
    distancias = 6371 * c

    min_idx = np.argmin(distancias)
    distancia_min = distancias[min_idx]
    nombre_nodo = nodos_validos.iloc[min_idx]['Nodo']

    logging.info(f"Nodo más cercano encontrado: {nombre_nodo}. Distancia: {distancia_min:.2f} km")

    return nombre_nodo

def esperar_carga_pagina(driver, timeout=20):
    try:
        WebDriverWait(driver, timeout).until(EC.presence_of_element_located((By.XPATH, "//body")))
        WebDriverWait(driver, timeout).until_not(EC.presence_of_element_located((By.ID, "loadingIndicator")))
    except TimeoutException:
        logging.warning("Tiempo de espera excedido al cargar la página")

def eliminar_ot_de_TB_inicial(ot, engine):
    try:
        with engine.connect() as connection:
            query = text("DELETE FROM ccot.espejo WHERE `Orden de trabajo` = :ot LIMIT 1;")
            connection.execute(query, {"ot": ot})
            connection.commit()
            logging.info(f"{Fore.RED}OT {ot} eliminada de la tabla espejo.{Style.RESET_ALL}")           
    except Exception as e:
        logging.error(f"Error al eliminar la OT {ot} de la tabla espejo: {str(e)}")

def guardar_ot_en_db(ot, datos, engine, tabla_simple):
    try:
        latitud = datos.get('Latitud')
        longitud = datos.get('Longitud')
        latitud = float(latitud) if latitud and latitud.strip() else None
        longitud = float(longitud) if longitud and longitud.strip() else None
        ciudad = datos.get('Ciudad')
        nodo_mas_cercano = datos.get('Nodo_Mas_Cercano', '')

        df = pd.DataFrame({
            'OT': [ot],
            'NOMBRE_CLIENTE': [datos.get('Nombre del Cliente', '')],
            'TITULO_PLANTILLA': [datos.get('Titulo plantilla', '')],
            'SEGMENTO': [datos.get('Segmento', '')],
            'SUBSEGMENTO': [datos.get('Subsegmento', '')],
            'PUERTOS': [datos.get('Puerto', '')],
            'DIRECCION': [datos.get('Dirección', '')],
            'CONTACTO': [datos.get('Contacto', '')],
            'HORARIO_DE_ATENCION': [datos.get('Horario', '')],
            'TIPO_DE_PERMISOS': [datos.get('Permisos Especiales', '')],
            'CODIGO_S': [datos.get('Código de Servicio', '')],
            'NODO': [datos.get('Nodo_Plantilla', '')],
            'NODO_MAS_CERCANO': [nodo_mas_cercano], 
            'CIUDAD': [ciudad],
            'TIPO_DE_PUERTO': [datos.get('Tipo Puerto', '')],
            'CONVENIENTE': [datos.get('Conveniente', '')],
            'FECHA_PROGRAMACION': [datos.get('Fecha', '')],
            'PRIORIDAD': [datos.get('Prioridad', '')],
            'LATITUD': [latitud],
            'LONGITUD': [longitud]
        })

        with engine.connect() as connection:
            df.to_sql(tabla_simple, con=connection, if_exists='append', index=False)
            logging.info(f"{Fore.BLUE}OT {ot} guardada en la base de datos.{Style.RESET_ALL}")

        #eliminar_ot_de_TB_inicial(ot, engine)

    except Exception as e:
        logging.error(f"Error al guardar la OT {ot} en la base de datos: {str(e)}")
        try:
            connection.rollback()
        except Exception as rollback_error:
            logging.error(f"Error al hacer rollback: {str(rollback_error)}")

def procesar_ot_con_reintentos(driver, ot, segmento, coordenadas_nodos, max_intentos=2):
    intentos = 0
    tiempo_espera_base = 5

    while intentos < max_intentos:
        try:
            logging.info(f"Intento {intentos + 1} para OT {ot}...")
            driver.get("https://controldesk.claro.net.co/maximo/")
            navegar_a_seguimiento_ot(driver)

            buscar_ot(driver, ot)
            WebDriverWait(driver, 30).until(EC.presence_of_element_located((By.XPATH, "//body")))  
            verificar_y_clickear_elemento(driver)
            time.sleep(3)

            datos = procesar_ot(driver, ot, segmento, coordenadas_nodos)
            if datos:
                return datos

        except Exception as e:
            logging.error(f"Intento {intentos + 1} fallido para OT {ot}: {e}")
            logging.error(traceback.format_exc())
            intentos += 1
            time.sleep(tiempo_espera_base * (2 ** intentos))
            driver.refresh()

    logging.error(f"No se pudo procesar la OT {ot} después de {max_intentos} intentos.")
    return None

def procesar_ots_desde_base_datos(engine):
    df = obtener_base_datos(engine)
    if df is None or df.empty:
        logging.info("No se encontraron datos en la consulta.")
        return

    if all(df['Tipo de trabajo'].str.contains('CCOAX', case=False, na=False)):
        logging.info("Se encontraron solo OTs de tipo CCOAX.")
        return

    df_filtrado = df[
        (df['Tipo de trabajo'].str.lower().str.contains('cfibra', na=False)) & 
        (~df['Aliado'].str.lower().str.contains('atp', na=False))
    ]

    logging.info(f"Total de OTs obtenidas: {len(df)}")
    logging.info(f"OTs de tipo fibra (excluyendo ATP): {len(df_filtrado)}")

    if df_filtrado.empty:
        logging.info("No hay nuevas OTs para procesar.")
        return

    ots = df_filtrado['Orden de trabajo'].tolist()
    segmentos = df_filtrado['Segmento'].tolist()

    usuario = "38101584"
    contraseña = "Estola15.."


    #Hay que actuliar el archivo de web driver segun la version de Edge instalada
    driver_path = r"C:\edgedriver_win64\msedgedriver.exe"
    service = Service(executable_path=driver_path)
    driver = webdriver.Edge(service=service, options=edge_options)

    url_maximo = "https://controldesk.claro.net.co/maximo/"
    logging.info(f"Accediendo a: {url_maximo}")
    driver.get(url_maximo)

    time.sleep(3)

    xpath_usuario = "//input[@name='j_username' or contains(@id, 'j_username')]"
    xpath_contraseña = "//input[@type='password'or contains(@id, 'j_password')]"
    xpath_iniciar = "//button[contains(text(), 'Iniciar sesión') or contains(@class, 'tiv_btn')]"

    try:
        elemento_usuario = WebDriverWait(driver, 20).until(EC.presence_of_element_located((By.XPATH, xpath_usuario)))
        elemento_usuario.send_keys(usuario)

        elemento_contraseña = WebDriverWait(driver, 20).until(EC.presence_of_element_located((By.XPATH, xpath_contraseña)))
        elemento_contraseña.send_keys(contraseña)

        elemento_iniciar = WebDriverWait(driver, 20).until(EC.element_to_be_clickable((By.XPATH, xpath_iniciar)))
        elemento_iniciar.click()

        logging.info("Inicio de sesión exitoso")
    except Exception as e:
        logging.error(f"Error al iniciar sesión: {e}")
        driver.quit()
        return

    navegar_a_seguimiento_ot(driver)

    coordenadas_nodos = obtener_coordenadas_nodos()

    max_intentos = 3

    for i, (ot, segmento) in enumerate(zip(ots, segmentos)):
        intentos = 0
        while intentos < max_intentos:
            try:
                logging.info(f"{Fore.MAGENTA}Procesando OT {i+1}/{len(ots)}: {ot}{Style.RESET_ALL}")
                buscar_ot(driver, ot)

                WebDriverWait(driver, 30).until(EC.presence_of_element_located((By.XPATH, "//body")))

                verificar_y_clickear_elemento(driver)
                time.sleep(3)

                datos_ot = procesar_ot_con_reintentos(driver, ot, segmento, coordenadas_nodos)

                if not datos_ot:
                    raise Exception("No se obtuvieron datos para esta OT")

                guardar_ot_en_db(ot, datos_ot, engine, 'simple_om')

                logging.info(f"Datos extraídos para OT {ot}:")
                for key, value in datos_ot.items():
                    logging.info(f"  {key}: {value}")

                break
            except Exception as e:
                logging.error(f"Error al procesar OT {ot}: {str(e)}")
                logging.error(traceback.format_exc())
                intentos += 1
                if intentos < max_intentos:
                    logging.info(f"Reintentando OT {ot} (Intento {intentos + 1}/{max_intentos})")
                else:
                    logging.error(f"No se pudo procesar la OT {ot} después de {max_intentos} intentos.")
            time.sleep(3)

    logging.info("Procesamiento de OTs completado")
    driver.quit()

def lanzador():
    logging.info("Simple iniciado")
    try:
        procesar_ots_desde_base_datos(engine)
    except Exception as e:
        logging.error(f"Error al ejecutar la tarea: {e}")
        logging.error(traceback.format_exc())
    logging.info("Función completada.")
    return

lanzador()


# # Lanzar la función principal
# if __name__ == "__main__":
#     lanzador()
#     schedule.every(15).minutes.do(lanzador)
#     while True:
#         schedule.run_pending()
#         time.sleep(1)
