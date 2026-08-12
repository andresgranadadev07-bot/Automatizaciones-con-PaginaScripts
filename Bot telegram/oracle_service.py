from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver import ActionChains
from selenium.webdriver.common.keys import Keys
import pyautogui
import threading
import time
import os
from datetime import datetime, timedelta, date

URL_ORACLE = "https://amx-res-co.fs.ocs.oraclecloud.com/"

FESTIVOS = {
    date(2026, 7, 13),
    date(2026, 7, 20),
    date(2026, 8, 7),
    date(2026, 8, 17),
    date(2026, 10, 12),
    date(2026, 11, 2),
    date(2026, 11, 16),
    date(2026, 12, 8),
    date(2026, 12, 25),
}

# Coordenadas AM y PM
X_AM = 1062
Y_AM = 651

X_PM = 1069
Y_PM = 872

X_GUARDAR = 1828
Y_GUARDAR = 968


class OracleBot:
    def __init__(self):
        self.driver = None
        self.wait = None

    # =========================================================
    # SESIÓN / INICIALIZACIÓN
    # =========================================================
    def keepalive(self, intervalo=60):
        while True:
            time.sleep(intervalo)
            try:
                self.driver.execute_script(
                    "window.dispatchEvent(new MouseEvent('mousemove'));"
                )
            except:
                break

    def iniciar(self):
        perfil_path = os.path.join(
            os.path.expanduser("~"),
            "selenium_perfil_oracle"
        )
        options = Options()
        options.add_argument(f"--user-data-dir={perfil_path}")
        options.add_argument("--profile-directory=Default")
        self.driver = webdriver.Chrome(
            service=Service(ChromeDriverManager().install()),
            options=options
        )
        self.driver.maximize_window()
        self.driver.get(URL_ORACLE)
        input("Inicia sesión y ENTER...")
        self.wait = WebDriverWait(self.driver, 30)
        threading.Thread(
            target=self.keepalive,
            daemon=True
        ).start()
        print("✅ Oracle iniciado")

    def cerrar(self):
        if self.driver:
            self.driver.quit()

    # =========================================================
    # NAVEGACIÓN / BÚSQUEDA
    # =========================================================
    def abrir_cuota(self):
        boton = self.wait.until(
            EC.element_to_be_clickable(
                (By.CSS_SELECTOR, "a.global-navigation-item--quota")
            )
        )
        self.driver.execute_script(
            "arguments[0].click();",
            boton
        )
        print("✅ Cuota abierta")

    def buscar_ciudad(self, ciudad):
        time.sleep(3)
        inputs = self.driver.find_elements(By.TAG_NAME, "input")
        caja = None
        for inp in inputs:
            try:
                placeholder = inp.get_attribute("placeholder")
                if placeholder and "Nombre" in placeholder:
                    caja = inp
                    break
            except:
                pass
        if not caja:
            raise Exception("No encontré búsqueda")
        caja.click()
        caja.clear()
        caja.send_keys(ciudad)
        print(f"🔍 Buscando ciudad: {ciudad}")
        time.sleep(4)
        span = self.wait.until(
            EC.presence_of_element_located(
                (
                    By.XPATH,
                    f"//span[contains(translate(text(),'abcdefghijklmnopqrstuvwxyz','ABCDEFGHIJKLMNOPQRSTUVWXYZ'),'{ciudad.upper()}')]"
                )
            )
        )
        ActionChains(self.driver).double_click(span).perform()
        print(f"✅ Ciudad seleccionada: {ciudad}")

    def esperar_tabla(self):
        self.wait.until(
            EC.presence_of_element_located(
                (By.CSS_SELECTOR, "div.cell-data-container")
            )
        )
        print("✅ Tabla cargada")

    # =========================================================
    # FECHAS / CALENDARIO
    # =========================================================
    def obtener_fecha_objetivo(self, dia_excel):
        mapa = {
            "LUN": 0,
            "MAR": 1,
            "MIE": 2,
            "JUE": 3,
            "VIE": 4,
            "SAB": 5
        }
        hoy = datetime.now()
        objetivo = mapa[dia_excel]
        dias = (objetivo - hoy.weekday()) % 7
        if dias == 0:
            dias = 7
        fecha = hoy + timedelta(days=dias)
        # Buscar el siguiente mismo día si es festivo
        # (timedelta(days=7) avanza sobre la fecha real del calendario,
        # por lo que cruza de mes a mes automáticamente sin lógica extra)
        while fecha.date() in FESTIVOS:
            print(f"🚫 {fecha.strftime('%d/%m/%Y')} es festivo, buscando siguiente {dia_excel}...")
            fecha += timedelta(days=7)
        print("✅ Fecha utilizada:", fecha.strftime("%d/%m/%Y"))
        return fecha.day

    def abrir_calendario(self):
        boton = self.wait.until(
            EC.element_to_be_clickable(
                (
                    By.CSS_SELECTOR,
                    "button[data-ofsc-id='toolbar-date-button-value']"
                )
            )
        )
        boton.click()

    def seleccionar_dia(self, dia):
        boton = self.wait.until(
            EC.element_to_be_clickable(
                (
                    By.XPATH,
                    f"//a[@role='checkbox' and normalize-space(text())='{dia}']"
                )
            )
        )
        boton.click()
        print(f"✅ Día {dia} seleccionado")
        time.sleep(3)

    # =========================================================
    # QUOTA
    # =========================================================
    def obtener_timeslot(self, franja):
        if franja == "AM":
            return "69"
        return "39"

    def obtener_quota_actual(self, timeslot):
        try:
            celda = self.driver.find_element(
                By.CSS_SELECTOR,
                f"div.cell-data-container[data-ofsc-field='quota'][data-ofsc-time-slot='{timeslot}']"
            )
            texto = celda.text.strip()
            if texto == "":
                return 0
            return int(texto)
        except:
            return 0

    def abrir_cupo(self, dia, franja, cupos):
        print("1 -> Calculando fecha")
        dia_numero = self.obtener_fecha_objetivo(dia)

        print("2 -> Abriendo calendario")
        self.abrir_calendario()

        print("3 -> Seleccionando día")
        self.seleccionar_dia(dia_numero)

        print("4 -> Obteniendo timeslot")
        timeslot = self.obtener_timeslot(franja)

        print("5 -> Leyendo quota")
        quota_actual = self.obtener_quota_actual(timeslot)
        quota_objetivo = cupos * 110

        print(f"Quota actual: {quota_actual}")
        print(f"Quota objetivo: {quota_objetivo}")

        if quota_actual >= quota_objetivo:
            print("⚠️ Ya está lleno")
            return False

        print("6 -> Esperando tabla")
        time.sleep(2)

        # =========================
        # SCROLL TABLA (solo PM)
        # =========================
        if franja == "PM":
            print("Bajando tabla...")
            pyautogui.scroll(-700)
            time.sleep(1)

        # =========================
        # CLICK CELDA QUOTA
        # =========================
        print("7 -> Ir a la celda")
        if franja == "AM":
            pyautogui.moveTo(X_AM, Y_AM, duration=0.5)
        else:
            pyautogui.moveTo(X_PM, Y_PM, duration=0.5)
        pyautogui.doubleClick()
        time.sleep(1)

        # =========================
        # BORRAR VALOR
        # =========================
        print("8 -> Seleccionar texto")
        pyautogui.hotkey("ctrl", "a")
        time.sleep(0.5)
        print("9 -> Borrar")
        pyautogui.press("backspace")
        time.sleep(0.5)

        # =========================
        # ESCRIBIR NUEVA QUOTA
        # =========================
        print("10 -> Escribiendo")
        pyautogui.write(str(quota_objetivo), interval=0.08)
        time.sleep(1)
        print("11 -> Enter")
        pyautogui.press("enter")
        time.sleep(2)

        # =========================
        # GUARDAR
        # =========================
        print("12 -> Guardar")
        pyautogui.moveTo(X_GUARDAR, Y_GUARDAR, duration=0.5)
        pyautogui.click()
        time.sleep(3)

        # Volver a subir la tabla si estábamos en PM
        if franja == "PM":
            pyautogui.scroll(700)

        print("✅ Cupo abierto")
        return True