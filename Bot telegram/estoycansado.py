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
  -> buscamos la celda de quota/used que tenga ese mismo "top" + la
  fecha y el time-slot (AM/PM) correctos.

Lógica de negocio agregada (robo de cupo Instalaciones -> Mantenimiento):
- Antes de escribir en Mantenimiento, se revisa si esa fila/día/franja
  ya está realmente ocupada (quota Y used con valor) -> si es así, no
  se toca, se pasa a la siguiente semana.
- Si Mantenimiento no está ocupado, se revisa Instalaciones DTH
  Unificada en esa misma fecha/franja:
    * Si Instalaciones tiene cupo (quota > 0) y NO tiene "used" 
      (no se ha usado su cupo), se le "roba": se limpia su celda de 
      quota (se pone en 0) y se escribe el cupo objetivo completo en 
      Mantenimiento.
    * Si Instalaciones NO tiene cupo (quota = 0), se escribe directo 
      en Mantenimiento.
    * Si Instalaciones YA tiene "used" (tiene citas agendadas), no se 
      puede robar, y se escribe directo en Mantenimiento.

Lógica de suma de cupos:
- Si Mantenimiento ya tiene un valor en quota (ej: 100) y used tiene un valor (ej: 97),
  significa que ya se ha usado 1 cupo de los disponibles.
- Si la ciudad tiene 2 cupos (220 minutos), y ya hay 100 en quota,
  entonces se debe sumar 110 más para llegar a 220.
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

# Categorías fijas a editar / consultar.
CATEGORIA_MANTENIMIENTO = "Mantenimientos DTH Unificada"
CATEGORIA_INSTALACIONES = "Instalaciones DTH Unificada"

# Tope de semanas hacia adelante que se buscarán si el cupo ya está lleno,
# para no quedar en un loop infinito si algo sale mal.
MAX_INTENTOS_SIGUIENTE_SEMANA = 15

# Tope de intentos de scroll para encontrar la segunda ocurrencia
# (fila PM) de una categoría en el grid virtualizado.
MAX_INTENTOS_SCROLL_FRANJA = 6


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
    # SCROLL DENTRO DEL DATAGRID (para forzar render de filas
    # que están más abajo por virtualización)
    # =========================================================
    def hacer_scroll_grid_abajo(self, pixeles=250):
        """
        Sube por los padres del rail vertical (ps__rail-y) hasta
        encontrar el contenedor real con scroll (scrollHeight >
        clientHeight) y le suma scrollTop.
        """
        try:
            # Intentar primero con el rail
            rail = self.driver.find_element(By.XPATH, "//div[contains(@class,'ps__rail-y')]")
            contenedor_scroll = self.driver.execute_script(
                """
                let el = arguments[0];
                while (el) {
                    if (el.scrollHeight > el.clientHeight + 5) { return el; }
                    el = el.parentElement;
                }
                return null;
                """,
                rail,
            )
        except Exception:
            # Si no encuentra el rail, intentar con el thumb
            try:
                thumb = self.driver.find_element(By.XPATH, "//div[contains(@class,'ps__thumb-y')]")
                contenedor_scroll = self.driver.execute_script(
                    """
                    let el = arguments[0];
                    while (el) {
                        if (el.scrollHeight > el.clientHeight + 5) { return el; }
                        el = el.parentElement;
                    }
                    return null;
                    """,
                    thumb,
                )
            except Exception:
                print("⚠️ No encontré el rail ni el thumb de scroll.")
                return False

        if contenedor_scroll is None:
            print("⚠️ No encontré un contenedor con scroll real.")
            return False

        # Scroll hacia abajo
        self.driver.execute_script(
            "arguments[0].scrollTop = arguments[0].scrollTop + arguments[1];",
            contenedor_scroll,
            pixeles,
        )
        time.sleep(0.8)  # Esperar a que renderice
        return True

    def hacer_scroll_hasta_encontrar(self, categoria, franja, max_intentos=MAX_INTENTOS_SCROLL_FRANJA):
        """
        Hace scroll hacia abajo hasta encontrar la ocurrencia de la categoría
        correspondiente a la franja solicitada.
        """
        idx = 0 if franja == "AM" else 1
        intentos = 0
        
        while intentos < max_intentos:
            tops = self.obtener_tops_categoria_todos(categoria)
            if len(tops) > idx:
                return True  # Encontrado
            
            print(f"↕️ Haciendo scroll para buscar franja {franja} de '{categoria}'...")
            self.hacer_scroll_grid_abajo(200)
            intentos += 1
        
        return False

    # =========================================================
    # UBICAR FILA(S) POR TEXTO DE CATEGORÍA
    # =========================================================
    @staticmethod
    def _extraer_top(estilo):
        if not estilo:
            return None
        match = re.search(r"top:\s*([\d.]+)px", estilo)
        return float(match.group(1)) if match else None

    def obtener_tops_categoria_todos(self, categoria):
        """
        Busca TODAS las ocurrencias del header de fila cuyo texto sea
        EXACTAMENTE 'categoria' y devuelve la lista de 'top' (en px)
        ordenada de menor a mayor. Si el grid está virtualizado, solo
        vuelve lo que esté actualmente renderizado en el DOM.
        """
        xpath = (
            "//div[contains(@class,'oj-datagrid-header-cell-content') "
            f"and normalize-space(text())='{categoria}']"
        )
        headers = self.driver.find_elements(By.XPATH, xpath)
        tops = []
        for header_contenido in headers:
            contenedor = header_contenido.find_element(By.XPATH, "./..")
            estilo = contenedor.get_attribute("style")
            top = self._extraer_top(estilo)
            if top is not None:
                tops.append(top)
        tops.sort()
        return tops

    def obtener_top_categoria(self, categoria):
        """
        Compatibilidad con la versión anterior: devuelve el 'top' de la
        PRIMERA ocurrencia de la categoría (equivalente a franja AM).
        """
        xpath = (
            "//div[contains(@class,'oj-datagrid-header-cell-content') "
            f"and normalize-space(text())='{categoria}']"
        )
        header_contenido = self.wait.until(
            EC.presence_of_element_located((By.XPATH, xpath))
        )
        contenedor = header_contenido.find_element(By.XPATH, "./..")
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

    def obtener_top_por_franja(self, categoria, franja):
        """
        Devuelve el 'top' de la fila de 'categoria' correspondiente a la
        franja pedida ("AM" o "PM"), asumiendo que el texto de la
        categoría aparece dos veces en el grid: la 1ra ocurrencia
        (top más chico) es la fila AM y la 2da (top más grande) es PM.
        """
        # Primero intentar encontrar sin scroll
        tops = self.obtener_tops_categoria_todos(categoria)
        idx = 0 if franja == "AM" else 1
        
        # Si no hay suficientes ocurrencias, hacer scroll
        if len(tops) <= idx:
            print(f"🔄 Buscando ocurrencia #{idx+1} de '{categoria}' para franja {franja}...")
            encontrado = self.hacer_scroll_hasta_encontrar(categoria, franja)
            if not encontrado:
                raise Exception(
                    f"No se pudo encontrar la ocurrencia #{idx+1} de '{categoria}' "
                    f"para franja {franja} después de {MAX_INTENTOS_SCROLL_FRANJA} intentos."
                )
            tops = self.obtener_tops_categoria_todos(categoria)
        
        if len(tops) <= idx:
            raise Exception(
                f"No hay suficientes ocurrencias de '{categoria}'. "
                f"Esperadas: al menos {idx+1}, encontradas: {len(tops)}"
            )
        
        top = tops[idx]
        print(f"✅ '{categoria}' ({franja}) encontrado en top={top}px")
        return top

    # =========================================================
    # UBICAR CUALQUIER CELDA (quota o used) QUE COMPARTA EL 'top' DE LA FILA
    # =========================================================
    def obtener_celda_campo(self, top_fila, fecha_str, timeslot, campo):
        """
        Entre todas las celdas 'data-ofsc-field=<campo>' (campo = "quota"
        o "used") que coincidan con la fecha y el time-slot pedidos,
        retorna la que esté en el mismo 'top' que la fila buscada.
        """
        # Buscar las celdas
        selector = f"div.cell-data-container[data-ofsc-field='{campo}'][data-ofsc-date='{fecha_str}'][data-ofsc-time-slot='{timeslot}']"
        candidatas = self.driver.find_elements(By.CSS_SELECTOR, selector)

        if not candidatas:
            raise Exception(
                f"No encontré ninguna celda de '{campo}' para fecha={fecha_str} "
                f"timeslot={timeslot}. ¿La columna de esa fecha está visible en pantalla?"
            )

        for celda in candidatas:
            try:
                contenedor = celda.find_element(By.XPATH, "./..")
                estilo = contenedor.get_attribute("style")
                top_celda = self._extraer_top(estilo)
                if top_celda is not None and abs(top_celda - top_fila) < 0.5:
                    return celda
            except Exception:
                continue

        # Si no encuentra la celda exacta, intentar scroll y buscar nuevamente
        print(f"⚠️ No encontré celda de '{campo}' en top={top_fila}px, intentando scroll...")
        self.hacer_scroll_grid_abajo(100)
        time.sleep(0.5)
        
        # Reintentar una vez más
        candidatas = self.driver.find_elements(By.CSS_SELECTOR, selector)
        
        for celda in candidatas:
            try:
                contenedor = celda.find_element(By.XPATH, "./..")
                estilo = contenedor.get_attribute("style")
                top_celda = self._extraer_top(estilo)
                if top_celda is not None and abs(top_celda - top_fila) < 0.5:
                    return celda
            except Exception:
                continue

        raise Exception(
            f"Encontré {len(candidatas)} celda(s) de '{campo}' para esa fecha/timeslot, "
            f"pero ninguna coincide con top={top_fila}px."
        )

    def obtener_celda_quota(self, top_categoria, fecha_str, timeslot):
        """Compatibilidad con la versión anterior."""
        return self.obtener_celda_campo(top_categoria, fecha_str, timeslot, "quota")

    def leer_valor_celda(self, celda):
        """
        Lee el texto ya mostrado en el div (sin entrar en modo edición).
        Si está vacío o no es numérico, se considera 0.
        """
        try:
            texto = celda.text.strip()
            if texto == "":
                return 0
            try:
                return int(texto)
            except ValueError:
                print(f"⚠️ Valor no numérico en la celda ('{texto}'), se asume 0")
                return 0
        except Exception:
            return 0

    # =========================================================
    # ACTIVAR EDICIÓN (doble clic real) Y ESCRIBIR VALOR
    # =========================================================
    def editar_celda(self, celda, valor):
        """
        Simula el doble clic real que haces manualmente para que Oracle JET
        cree su editor dinámico, y luego escribe el valor con Selenium.
        """
        # Scroll a la celda
        self.driver.execute_script(
            "arguments[0].scrollIntoView({block: 'center'});", celda
        )
        time.sleep(0.3)

        print(f"🖱️ Doble clic para activar edición en celda...")
        ActionChains(self.driver).double_click(celda).perform()
        time.sleep(0.8)

        # Buscar el input
        try:
            # Buscar input dentro de la celda
            input_editor = celda.find_element(By.TAG_NAME, "input")
        except Exception:
            # Buscar en el contenedor
            try:
                contenedor = celda.find_element(By.XPATH, "./..")
                input_editor = contenedor.find_element(By.TAG_NAME, "input")
            except Exception:
                # Buscar en toda la página
                print("⚠️ Buscando input en toda la página...")
                inputs_visibles = [
                    inp for inp in self.driver.find_elements(By.TAG_NAME, "input")
                    if inp.is_displayed()
                ]
                if not inputs_visibles:
                    raise Exception("No se encontró ningún input visible.")
                input_editor = inputs_visibles[-1]

        # Escribir el valor
        print(f"⌨️ Escribiendo valor: {valor}")
        input_editor.send_keys(Keys.CONTROL, "a")
        input_editor.send_keys(Keys.BACKSPACE)
        if valor > 0:
            input_editor.send_keys(str(valor))
        # Si es 0, dejar vacío
        input_editor.send_keys(Keys.ENTER)
        time.sleep(1)

        # Guardar
        print("💾 Presionando botón Guardar...")
        try:
            boton_guardar = self.wait.until(
                EC.element_to_be_clickable(
                    (By.XPATH, "//oj-button[@ofsc-role='cfg-save-btn']//button")
                )
            )
            boton_guardar.click()
        except Exception:
            print("⚠️ No se encontró el botón Guardar, intentando con el otro selector...")
            boton_guardar = self.wait.until(
                EC.element_to_be_clickable(
                    (By.XPATH, "//oj-button[contains(@label, 'Guardar')]//button")
                )
            )
            boton_guardar.click()
        
        time.sleep(2)
        print("✅ Valor ingresado y guardado")

    # =========================================================
    # FLUJO COMPLETO PARA UNA CATEGORÍA / DÍA / FRANJA CON ROBO Y SUMA
    # =========================================================
    def abrir_cupo_con_robo(self, dia_excel, franja, cupos):
        """
        franja: "AM" o "PM" (mismo criterio que el bot original)
        cupos: número de citas (se multiplica x110 para obtener los minutos)
        
        Lógica completa:
        1. Calcular el cupo objetivo total (cupos * 110)
        2. Verificar Mantenimiento:
           - Si tiene quota y used > 0: está ocupado, pasar a siguiente semana
           - Si tiene quota y used = 0: no está en uso, se puede agregar
           - Si tiene quota parcial (ej: 100) y used > 0: se puede sumar otro cupo
        3. Verificar Instalaciones:
           - Si tiene quota > 0 y used = 0: robar cupo (poner 0)
           - Si tiene used > 0: no se puede robar
        4. Calcular el valor final para Mantenimiento:
           - Si Mantenimiento ya tiene valor, sumar 110 (un cupo más)
           - Si está vacío, poner el valor total (cupos * 110)
        """
        timeslot = "69" if franja == "AM" else "39"
        cupo_por_cita = 110
        quota_objetivo_total = cupos * cupo_por_cita  # Ej: 2 cupos = 220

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

            # Obtener top de Mantenimiento para la franja específica
            print(f"4 -> Ubicando fila de Mantenimiento ({franja}):", CATEGORIA_MANTENIMIENTO)
            top_mant = self.obtener_top_por_franja(CATEGORIA_MANTENIMIENTO, franja)

            # Obtener top de Instalaciones para la franja específica
            print(f"5 -> Ubicando fila de Instalaciones ({franja}):", CATEGORIA_INSTALACIONES)
            top_inst = self.obtener_top_por_franja(CATEGORIA_INSTALACIONES, franja)

            # Obtener todas las celdas necesarias
            print("6 -> Obteniendo celdas de Mantenimiento")
            celda_mant_quota = self.obtener_celda_campo(top_mant, fecha_str, timeslot, "quota")
            celda_mant_used = self.obtener_celda_campo(top_mant, fecha_str, timeslot, "used")
            
            print("7 -> Obteniendo celdas de Instalaciones")
            celda_inst_quota = self.obtener_celda_campo(top_inst, fecha_str, timeslot, "quota")
            celda_inst_used = self.obtener_celda_campo(top_inst, fecha_str, timeslot, "used")

            # Leer valores actuales
            val_mant_quota = self.leer_valor_celda(celda_mant_quota)
            val_mant_used = self.leer_valor_celda(celda_mant_used)
            val_inst_quota = self.leer_valor_celda(celda_inst_quota)
            val_inst_used = self.leer_valor_celda(celda_inst_used)

            print(f"   Mantenimiento -> quota={val_mant_quota} used={val_mant_used}")
            print(f"   Instalaciones -> quota={val_inst_quota} used={val_inst_used}")

            # ---------------------------------------------------
            # CASO 1: Mantenimiento ya tiene cupo completo y está en uso
            # ---------------------------------------------------
            if val_mant_quota >= quota_objetivo_total and val_mant_used > 0:
                intentos += 1
                print(
                    f"⚠️ {fecha_str} ({franja}) Mantenimiento ya tiene cupo completo y en uso. "
                    "Buscando la siguiente semana..."
                )
                if intentos >= MAX_INTENTOS_SIGUIENTE_SEMANA:
                    print(
                        f"❌ Se alcanzó el máximo de {MAX_INTENTOS_SIGUIENTE_SEMANA} "
                        "intentos sin encontrar cupo libre."
                    )
                    return False
                fecha_obj = self.siguiente_fecha_valida(fecha_obj)
                continue

            # ---------------------------------------------------
            # CASO 2: Calcular el valor a escribir en Mantenimiento
            # ---------------------------------------------------
            valor_a_escribir = 0
            
            # 2a: Si Mantenimiento ya tiene un valor parcial (ej: 100)
            if val_mant_quota > 0 and val_mant_used > 0:
                # Ya se ha usado un cupo, sumar otro
                valor_a_escribir = val_mant_quota + cupo_por_cita
                print(f"📊 Mantenimiento ya tiene {val_mant_quota} y está en uso parcial. Sumando {cupo_por_cita} más = {valor_a_escribir}")
            
            # 2b: Si Mantenimiento tiene valor pero no está en uso (used=0)
            elif val_mant_quota > 0 and val_mant_used == 0:
                # No está en uso, se puede poner el total directamente
                valor_a_escribir = quota_objetivo_total
                print(f"📊 Mantenimiento tiene {val_mant_quota} pero no está en uso. Poniendo total: {valor_a_escribir}")
            
            # 2c: Si Mantenimiento está vacío
            else:
                valor_a_escribir = quota_objetivo_total
                print(f"📊 Mantenimiento vacío. Poniendo total: {valor_a_escribir}")

            # ---------------------------------------------------
            # CASO 3: Verificar si se puede robar de Instalaciones
            # ---------------------------------------------------
            if val_inst_used == 0:  # Instalaciones sin uso
                if val_inst_quota > 0:
                    print(
                        f"🔄 Instalaciones sin uso (used=0) y con cupo={val_inst_quota}. "
                        "Robando cupo (poniendo 0)..."
                    )
                    # Limpiar cupo de Instalaciones
                    self.editar_celda(celda_inst_quota, 0)
                    robo_exitoso = True
                else:
                    print("ℹ️ Instalaciones sin uso y sin cupo asignado.")
                    robo_exitoso = False
            else:
                print("🔒 Instalaciones ya tiene uso, no se puede robar cupo.")
                robo_exitoso = False

            # ---------------------------------------------------
            # CASO 4: Escribir en Mantenimiento
            # ---------------------------------------------------
            print(f"8 -> Escribiendo {valor_a_escribir} en Mantenimiento")
            self.editar_celda(celda_mant_quota, valor_a_escribir)
            print(f"✅ Cupo actualizado para Mantenimiento el {fecha_str} ({franja})")
            print(f"   Valor anterior: {val_mant_quota} -> Nuevo valor: {valor_a_escribir}")
            
            if robo_exitoso:
                print("✅ Cupo robado exitosamente de Instalaciones.")
            
            return True


# =========================================================
# EJECUCIÓN DESDE TERMINAL
# =========================================================
if __name__ == "__main__":
    print("🚀 Iniciando bot de Oracle...")
    bot = CategoriaBot()
    try:
        print("⏳ Esperando login manual...")
        bot.iniciar()  # Este método tiene un input esperando que presiones ENTER después del login
        
        print("📋 Abriendo módulo de cuota...")
        bot.abrir_cuota()

        ciudad = input("\n🏙️ Ciudad a buscar: ").strip()
        print(f"🔍 Buscando ciudad '{ciudad}'...")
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
                print("=" * 60)
                print(f"🔄 Procesando {item['dia']} {item['franja']} ({item['cupos']} cupos)...")
                print("=" * 60)
                bot.abrir_cupo_con_robo(
                    item["dia"],
                    item["franja"],
                    item["cupos"]
                )

    except Exception as e:
        print(f"❌ Error: {e}")
        import traceback
        traceback.print_exc()
    finally:
        input("\n⏹️ Presiona ENTER para cerrar el navegador...")
        bot.cerrar()