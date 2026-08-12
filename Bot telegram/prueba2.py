"""
oracle_categoria.py

Nueva metodología para abrir cupo en Oracle Field Service Cloud
buscando la fila por TEXTO de categoría (ej: "Mantenimientos DTH Unificada")
en lugar de depender de una posición fija de fila o de coordenadas de pantalla.

Este archivo NO modifica oracle_service.py. Solo hereda de OracleBot
para reutilizar login, navegación al módulo de cuota y búsqueda de ciudad.

Idea central:
- Cada fila del oj-datagrid (header a la izquierda, celdas a la derecha)
  está posicionada con un mismo valor de "top" en píxeles, aunque no
  exista relación padre-hijo en el DOM entre el header y la celda.
- Entonces: buscamos el header por texto exacto -> obtenemos su "top"
  -> buscamos la celda de quota que tenga ese mismo "top" + la fecha
  y el time-slot (AM/PM) correctos.
"""

import re
import time
from datetime import datetime, timedelta, date

from selenium.webdriver.common.by import By
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support import expected_conditions as EC

from oracle_service import OracleBot, FESTIVOS
from excel_service import buscar_lugar

# Categoría fija a editar. Si necesitas que esto también venga del Excel,
# avísame y agrego la columna correspondiente.
CATEGORIA = "Mantenimientos DTH Unificada"

# Tope de semanas hacia adelante que se buscarán si el cupo ya está lleno,
# para no quedar en un loop infinito si algo sale mal.
MAX_INTENTOS_SIGUIENTE_SEMANA = 15


class CategoriaBot(OracleBot):

    # =========================================================
    # FECHA OBJETIVO (día de la semana -> día numérico + objeto date)
    # =========================================================
    def calcular_fecha_objetivo(self, dia_excel):
        """
        Igual a la lógica de obtener_fecha_objetivo() del bot original,
        pero además devuelve el objeto date completo (lo necesitamos
        para armar el string data-ofsc-date="YYYY-MM-DD" y filtrar la celda).
        """
        mapa = {"LUN": 0, "MAR": 1, "MIE": 2, "JUE": 3, "VIE": 4, "SAB": 5}
        hoy = datetime.now()
        objetivo = mapa[dia_excel]
        dias = (objetivo - hoy.weekday()) % 7
        if dias == 0:
            dias = 7
        fecha = hoy + timedelta(days=dias)
        while fecha.date() in FESTIVOS:
            print(f"🚫 {fecha.strftime('%d/%m/%Y')} es festivo, buscando siguiente {dia_excel}...")
            fecha += timedelta(days=7)
        print("✅ Fecha utilizada:", fecha.strftime("%d/%m/%Y"))
        return fecha.day, fecha.date()

    @staticmethod
    def siguiente_fecha_valida(fecha_actual):
        """
        Dado un objeto date ya usado, avanza 7 días (misma día de semana)
        y sigue saltando de a 7 en 7 mientras caiga en FESTIVOS.
        """
        fecha = fecha_actual + timedelta(days=7)
        while fecha in FESTIVOS:
            print(f"🚫 {fecha.strftime('%d/%m/%Y')} es festivo, buscando la siguiente semana...")
            fecha += timedelta(days=7)
        return fecha

    # =========================================================
    # UBICAR LA FILA POR TEXTO DE CATEGORÍA
    # =========================================================
    def obtener_top_categoria(self, categoria):
        """
        Busca el header de fila cuyo texto sea EXACTAMENTE 'categoria'
        y devuelve el valor numérico de su 'top' en px.
        """
        xpath = (
            "//div[contains(@class,'oj-datagrid-header-cell-content') "
            f"and normalize-space(text())='{categoria}']"
        )
        header_contenido = self.wait.until(
            EC.presence_of_element_located((By.XPATH, xpath))
        )

        # el que tiene el estilo top/left es el contenedor padre
        contenedor = header_contenido.find_element(By.XPATH, "./..")

        # aseguramos que esté renderizado (por virtualización del grid)
        self.driver.execute_script(
            "arguments[0].scrollIntoView({block: 'center'});", contenedor
        )
        time.sleep(0.5)

        estilo = contenedor.get_attribute("style")
        top = self._extraer_top(estilo)
        if top is None:
            raise Exception(
                f"No pude extraer el 'top' del header de '{categoria}'. Style recibido: {estilo}"
            )
        print(f"✅ Categoría '{categoria}' encontrada en top={top}px")
        return top

    @staticmethod
    def _extraer_top(estilo):
        if not estilo:
            return None
        match = re.search(r"top:\s*([\d.]+)px", estilo)
        return float(match.group(1)) if match else None

    # =========================================================
    # UBICAR LA CELDA DE QUOTA QUE COMPARTE ESE MISMO 'top'
    # =========================================================
    def obtener_celda_quota(self, top_categoria, fecha_str, timeslot):
        """
        Entre todas las celdas 'data-ofsc-field=quota' que coincidan con
        la fecha y el time-slot pedidos, retorna la que esté en el mismo
        'top' que el header de la categoría (es decir, la misma fila).
        """
        candidatas = self.driver.find_elements(
            By.CSS_SELECTOR,
            f"div.cell-data-container[data-ofsc-field='quota']"
            f"[data-ofsc-date='{fecha_str}'][data-ofsc-time-slot='{timeslot}']"
        )

        if not candidatas:
            raise Exception(
                f"No encontré ninguna celda de quota para fecha={fecha_str} "
                f"timeslot={timeslot}. ¿La columna de esa fecha está visible en pantalla?"
            )

        for celda in candidatas:
            contenedor = celda.find_element(By.XPATH, "./..")
            estilo = contenedor.get_attribute("style")
            top_celda = self._extraer_top(estilo)
            if top_celda is not None and abs(top_celda - top_categoria) < 0.5:
                print(f"✅ Celda de quota localizada en top={top_celda}px")
                return celda

        raise Exception(
            f"Encontré {len(candidatas)} celda(s) de quota para esa fecha/timeslot, "
            f"pero ninguna coincide con top={top_categoria}px. "
            "Puede que la fila no esté renderizada (virtualización) o que haya "
            "más de una columna con esa misma fecha visible."
        )

    def leer_valor_celda(self, celda):
        """
        Lee el texto ya mostrado en el div (sin entrar en modo edición).
        Si está vacío o no es numérico, se considera 0.
        """
        texto = celda.text.strip()
        if texto == "":
            return 0
        try:
            return int(texto)
        except ValueError:
            print(f"⚠️ Valor no numérico en la celda ('{texto}'), se asume 0")
            return 0

    # =========================================================
    # ACTIVAR EDICIÓN (doble clic real) Y ESCRIBIR VALOR
    # =========================================================
    def editar_celda(self, celda, valor):
        """
        Simula el doble clic real que haces manualmente para que Oracle JET
        cree su editor dinámico, y luego escribe el valor con Selenium
        (no con pyautogui, para no depender de coordenadas de pantalla ni
        del foco de la ventana).
        """
        self.driver.execute_script(
            "arguments[0].scrollIntoView({block: 'center'});", celda
        )
        time.sleep(0.3)

        print("🖱️ Doble clic para activar edición...")
        ActionChains(self.driver).double_click(celda).perform()
        time.sleep(0.8)

        contenedor = celda.find_element(By.XPATH, "./..")

        # Oracle JET normalmente inyecta un <input> dentro del mismo
        # contenedor de la celda al activar el editor.
        try:
            input_editor = contenedor.find_element(By.TAG_NAME, "input")
        except Exception:
            # Plan B: si el input no quedó dentro del contenedor de la celda,
            # buscamos el último input visible que haya aparecido en la página.
            print("⚠️ No encontré el input dentro de la celda, buscando en toda la página...")
            inputs_visibles = [
                inp for inp in self.driver.find_elements(By.TAG_NAME, "input")
                if inp.is_displayed()
            ]
            if not inputs_visibles:
                raise Exception(
                    "El doble clic no activó ningún editor visible. "
                    "Revisa si Oracle JET necesita un evento adicional "
                    "(mousedown/mouseup manuales) para esta celda en particular."
                )
            input_editor = inputs_visibles[-1]

        print("⌨️ Escribiendo valor:", valor)
        input_editor.send_keys(Keys.CONTROL, "a")
        input_editor.send_keys(Keys.BACKSPACE)
        input_editor.send_keys(str(valor))
        input_editor.send_keys(Keys.ENTER)
        time.sleep(1)

        print("💾 Presionando botón Guardar...")
        boton_guardar = self.wait.until(
            EC.element_to_be_clickable(
                (By.XPATH, "//oj-button[@ofsc-role='cfg-save-btn']//button")
            )
        )
        boton_guardar.click()
        time.sleep(2)
        print("✅ Valor ingresado y guardado")

    # =========================================================
    # FLUJO COMPLETO PARA UNA CATEGORÍA / DÍA / FRANJA
    # =========================================================
    def abrir_cupo_por_categoria(self, categoria, dia_excel, franja, cupos):
        """
        franja: "AM" o "PM" (mismo criterio que el bot original)
        cupos: número de citas (se multiplica x110 para obtener los minutos,
               igual que en oracle_service.py)

        Si el día calculado ya tiene el cupo lleno (quota_objetivo alcanzada),
        se avanza automáticamente a la misma día de la semana siguiente
        (saltando festivos) y se reintenta, hasta encontrar un día disponible
        o hasta agotar MAX_INTENTOS_SIGUIENTE_SEMANA.
        """
        timeslot = "69" if franja == "AM" else "39"
        quota_objetivo = cupos * 110

        print("1 -> Calculando fecha objetivo")
        dia_numero, fecha_obj = self.calcular_fecha_objetivo(dia_excel)

        intentos = 0
        while True:
            fecha_str = fecha_obj.strftime("%Y-%m-%d")
            dia_numero = fecha_obj.day

            print(f"2 -> Abriendo calendario (intentando {fecha_str})")
            self.abrir_calendario()

            print("3 -> Seleccionando día")
            self.seleccionar_dia(dia_numero)

            print("4 -> Ubicando fila de la categoría:", categoria)
            top_categoria = self.obtener_top_categoria(categoria)

            print("5 -> Ubicando celda de quota (Cuota, minutos)")
            celda = self.obtener_celda_quota(top_categoria, fecha_str, timeslot)

            valor_actual = self.leer_valor_celda(celda)
            print(f"Valor actual en celda: {valor_actual} | Objetivo: {quota_objetivo}")

            if valor_actual >= quota_objetivo:
                intentos += 1
                print(f"⚠️ {fecha_str} ya está lleno ({valor_actual}). Buscando la siguiente semana...")
                if intentos >= MAX_INTENTOS_SIGUIENTE_SEMANA:
                    print(f"❌ Se alcanzó el máximo de {MAX_INTENTOS_SIGUIENTE_SEMANA} intentos sin encontrar cupo libre.")
                    return False
                fecha_obj = self.siguiente_fecha_valida(fecha_obj)
                continue

            print("6 -> Editando celda")
            self.editar_celda(celda, quota_objetivo)
            print(f"✅ Cupo abierto para {categoria} el {fecha_str} ({franja})")
            return True


# =========================================================
# EJECUCIÓN DESDE TERMINAL
# =========================================================
if __name__ == "__main__":
    bot = CategoriaBot()
    try:
        bot.iniciar()
        bot.abrir_cuota()

        ciudad = input("Ciudad a buscar: ").strip()
        bot.buscar_ciudad(ciudad)
        bot.esperar_tabla()

        print(f"📊 Leyendo capacidades de '{ciudad}' desde el Excel...")
        cupos_ciudad = buscar_lugar(ciudad)

        if not cupos_ciudad:
            print(f"❌ No encontré la ciudad '{ciudad}' en el Excel, o no tiene cupos configurados.")
        else:
            print(f"✅ Se encontraron {len(cupos_ciudad)} día(s)/franja(s) a procesar:")
            for item in cupos_ciudad:
                print(f"   - {item['dia']} {item['franja']}: {item['cupos']} cupos")

            for item in cupos_ciudad:
                print("=" * 50)
                print(f"Procesando {item['dia']} {item['franja']} ({item['cupos']} cupos)...")
                bot.abrir_cupo_por_categoria(
                    CATEGORIA,
                    item["dia"],
                    item["franja"],
                    item["cupos"]
                )

    finally:
        input("Presiona ENTER para cerrar el navegador...")
        bot.cerrar()