import os
import time
import math
import logging
import re
import traceback
import pandas as pd
import pymysql
from sqlalchemy import create_engine, text
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.edge.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, NoSuchElementException
from colorama import Fore, Style, init
import numpy as np
from typing import Optional
import schedule
from dotenv import load_dotenv
import tempfile

# ==========================
# Configuración inicial
# ==========================
load_dotenv()
pymysql.install_as_MySQLdb()  # registra pymysql como driver MySQL

# Configuración de colorama
init(autoreset=True)

# Conexión a la base de datos
usuario_mysql = os.getenv("DB_USER")
pass_mysql = os.getenv("DB_PASS")
host_mysql = os.getenv("DB_HOST")
puerto_mysql = os.getenv("DB_PORT")
db_mysql = os.getenv("DB_NAME")

engine = create_engine(
    f"mysql+pymysql://{usuario_mysql}:{pass_mysql}@{host_mysql}:{puerto_mysql}/{db_mysql}"
)

# ==========================
# Configuración del navegador
# ==========================
edge_options = Options()
edge_options.add_argument("--start-maximized")
edge_options.add_argument("--disable-notifications")
edge_options.add_argument("--disable-popup-blocking")

# Usar Selenium Manager (sin driver manual)
driver = webdriver.Edge(options=edge_options)

# ==========================
# Funciones de base de datos
# ==========================
def guardar_ot_en_db(df, tabla_simple):
    """Guarda un DataFrame en la tabla indicada"""
    try:
        df.to_sql(tabla_simple, con=engine, if_exists="append", index=False)
        print(Fore.GREEN + f"✔ Datos guardados en {tabla_simple}")
    except Exception as e:
        print(Fore.RED + f"❌ Error guardando en DB: {e}")


def eliminar_ot_de_TB_inicial(ot):
    """Elimina la OT procesada de la tabla espejo"""
    try:
        with engine.begin() as connection:
            query = text(
                "DELETE FROM ccot.espejo WHERE `Orden de trabajo` = :ot LIMIT 1;"
            )
            connection.execute(query, {"ot": ot})
        print(Fore.YELLOW + f"✔ OT {ot} eliminada de espejo")
    except Exception as e:
        print(Fore.RED + f"❌ Error eliminando OT {ot}: {e}")


# ==========================
# Funciones de scraping (ejemplo)
# ==========================
def buscar_ot(driver, ot):
    """Ejemplo: buscar OT en la página"""
    try:
        wait = WebDriverWait(driver, 10)
        input_ot = wait.until(
            EC.presence_of_element_located((By.ID, "input-orden-trabajo"))
        )
        input_ot.clear()
        input_ot.send_keys(ot)

        boton_buscar = driver.find_element(By.ID, "btn-buscar")
        boton_buscar.click()

        print(Fore.CYAN + f"🔍 Buscando OT: {ot}")
    except Exception as e:
        print(Fore.RED + f"❌ Error buscando OT {ot}: {e}")


def procesar_ot_con_reintentos(driver, ot, max_reintentos=3):
    """Procesa una OT con reintentos en caso de fallo"""
    for intento in range(1, max_reintentos + 1):
        try:
            buscar_ot(driver, ot)
            print(Fore.GREEN + f"✔ OT {ot} procesada correctamente")
            return True
        except Exception as e:
            print(
                Fore.RED
                + f"⚠ Error procesando OT {ot} (intento {intento}/{max_reintentos}): {e}"
            )
            time.sleep(3)

    print(Fore.RED + f"❌ OT {ot} falló después de {max_reintentos} intentos")
    return False


# ==========================
# Ejecución principal
# ==========================
if __name__ == "__main__":
    try:
        # Ejemplo de uso
        ot = "12345"
        procesar_ot_con_reintentos(driver, ot)
        eliminar_ot_de_TB_inicial(ot)

        driver.quit()
    except Exception as e:
        print(Fore.RED + f"❌ Error en ejecución principal: {e}")
        driver.quit()
