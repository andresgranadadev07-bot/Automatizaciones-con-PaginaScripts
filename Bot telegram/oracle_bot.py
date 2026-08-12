from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from webdriver_manager.chrome import ChromeDriverManager

from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

import os
import time
import threading


URL_ORACLE = "https://amx-res-co.fs.ocs.oraclecloud.com/"


class OracleBot:

    def __init__(self):
        self.driver = None
        self.wait = None

    def keepalive(self, intervalo=60):
        while True:
            time.sleep(intervalo)
            try:
                self.driver.execute_script(
                    "window.dispatchEvent(new MouseEvent('mousemove'));"
                )
                print("🔄 Keepalive")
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

        input("Inicia sesión manualmente y ENTER...")

        self.wait = WebDriverWait(self.driver, 30)

        hilo = threading.Thread(
            target=self.keepalive,
            daemon=True
        )
        hilo.start()

        print("✅ Oracle iniciado")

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
        caja = self.wait.until(
            EC.presence_of_element_located(
                (By.CSS_SELECTOR, "input[placeholder='Nombre o ID']")
            )
        )

        caja.clear()
        caja.send_keys(ciudad)

        print(f"✅ Ciudad buscada: {ciudad}")

    def esperar_tabla(self):
        self.wait.until(
            EC.presence_of_element_located(
                (By.CSS_SELECTOR, "div.cell-data-container")
            )
        )

        print("✅ Tabla cargada")

    def cerrar(self):
        if self.driver:
            self.driver.quit()