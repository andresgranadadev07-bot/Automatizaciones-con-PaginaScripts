import sys
from selenium import webdriver
from selenium.webdriver.chrome.service import Service as ChromeService
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.by import By
from selenium.webdriver.support.wait import WebDriverWait
import time
import base64
from datetime import datetime, timedelta
from dateutil.relativedelta import relativedelta
import os
import glob
import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from docx import Document
import shutil
from playwright.sync_api import sync_playwright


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
    fecha_inicio = (datetime.now() - relativedelta(months=2)).strftime("%d/%m/%Y")

    fechaInicio.send_keys(fecha_inicio)
    time.sleep(3)

    seguimiento = WebDriverWait(driver, 10).until(
        EC.presence_of_element_located((By.XPATH, "//button[.//span[normalize-space()='Generales']]"))
    )
    seguimiento.click()
    print("✓ Botón 'Seguimiento' clickeado")
    time.sleep(3)

    basefibra = WebDriverWait(driver, 10).until(
        EC.presence_of_element_located((By.XPATH, "//div[.//div[normalize-space()='Ots']]/button[@title='Exportar'] "))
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