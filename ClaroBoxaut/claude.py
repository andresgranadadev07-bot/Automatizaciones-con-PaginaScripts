"""
=============================================================
  AUTOMATIZACIÓN CLARO BOX – Consulta3 → Captura → Email
=============================================================
  Requisitos (instalar una sola vez):
    pip install pyautogui pillow pywin32 psutil pygetwindow

  Cómo ejecutar:
    python ClaroBox_automatizacion.py

  Lógica de horarios:
    - Ejecutar a las 8:00 AM  → filtra fecha ACTUAL  → envía a destinatarios
    - Ejecutar a las 4:00 PM  → filtra fecha MAÑANA  → envía a destinatarios
=============================================================
"""

import os
import sys
import time
import json
import tempfile
import logging
import subprocess
from datetime import datetime, timedelta
from pathlib import Path

# ── Dependencias opcionales (se validan al inicio) ───────────
try:
    import pyautogui
    import pygetwindow as gw
    from PIL import ImageGrab
    import win32com.client
    import win32con
    import win32gui
    import win32clipboard
    import psutil
except ImportError as e:
    print(f"\n[ERROR] Falta una dependencia: {e}")
    print("Ejecuta:  pip install pyautogui pillow pywin32 psutil pygetwindow")
    sys.exit(1)

# ─────────────────────────────────────────────────────────────
#  CONFIGURACIÓN  –  edita solo este bloque si cambia algo
# ─────────────────────────────────────────────────────────────
CARPETA_BASE  = r"D:\OneDrive - Comunicacion Celular S.A.- Comcel S.A\Escritorio\AutsAndres\ClaroBoxaut"
ARCHIVO_EXCEL = os.path.join(CARPETA_BASE, "BASE CLARO BOX (1)")

# Si el archivo no tiene extensión en la ruta, agrega .xlsx
if not ARCHIVO_EXCEL.endswith((".xlsx", ".xlsm", ".xls")):
    ARCHIVO_EXCEL += ".xlsx"

CORREO_DESTINO = "38518871@claro.com.co"   # Agregar más separados por punto y coma
CORREO_ORIGEN  = "38518871@claro.com.co"

# Nombre exacto de las hojas en el libro Excel
HOJA_CONSULTA  = "Consulta3"   # hoja que se refresca con Alt+J,T,F,A
HOJA_BASE      = "base"        # hoja donde están los filtros y la tabla

# Celda donde se posicionará el cursor antes de refrescar
CELDA_INICIO   = "A1"

# Tiempos de espera en segundos
ESPERA_ABRIR_EXCEL    = 20    # segundos para que Excel abra el archivo
ESPERA_REFRESH_QUERY  = 50   # espera tras enviar Alt+J,T,F,A (40-60 seg)
ESPERA_FILTRO_APLICAR = 3    # pausa tras aplicar cada filtro

# Fragmento del nombre de ventana para localizar Excel
FRAGMENTO_VENTANA = "BASE CLARO BOX"

# ─────────────────────────────────────────────────────────────
#  SESIÓN  (permite retomar si el script se interrumpe)
# ─────────────────────────────────────────────────────────────
CARPETA_TEMP = tempfile.gettempdir()
RUTA_SESION  = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sesion_clarobox.json")
NOMBRE_IMG   = f"clarobox_tabla_{datetime.now().strftime('%Y%m%d_%H%M%S')}.png"
RUTA_IMAGEN  = os.path.join(CARPETA_TEMP, NOMBRE_IMG)

PASOS = [
    "excel_abierto",
    "consulta3_refrescada",
    "captura_tomada",
    "correo_enviado",
]

# ─────────────────────────────────────────────────────────────
#  LOGGING
# ─────────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="[%(asctime)s]  %(message)s",
    datefmt="%H:%M:%S",
    handlers=[
        logging.StreamHandler(sys.stdout),
        logging.FileHandler(os.path.join(CARPETA_TEMP, "clarobox_log.txt"), encoding="utf-8")
    ]
)
log = logging.getLogger(__name__)

# ─────────────────────────────────────────────────────────────
#  GESTIÓN DE SESIÓN
# ─────────────────────────────────────────────────────────────

def sesion_cargar() -> dict:
    if os.path.exists(RUTA_SESION):
        try:
            with open(RUTA_SESION, "r", encoding="utf-8") as f:
                sesion = json.load(f)
            log.info(f"  Sesión previa encontrada: {RUTA_SESION}")
            log.info(f"  Iniciada el: {sesion.get('fecha_inicio', '?')}")
            log.info(f"  Pasos ya completados: {sesion.get('pasos_completados', [])}")
            return sesion
        except Exception as e:
            log.warning(f"  No se pudo leer la sesión ({e}). Se iniciará desde cero.")

    return {
        "fecha_inicio": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "pasos_completados": [],
        "ruta_imagen": ""
    }


def sesion_guardar(sesion: dict):
    try:
        with open(RUTA_SESION, "w", encoding="utf-8") as f:
            json.dump(sesion, f, indent=4, ensure_ascii=False)
    except Exception as e:
        log.warning(f"  No se pudo guardar la sesión: {e}")


def sesion_marcar(sesion: dict, paso: str):
    if paso not in sesion["pasos_completados"]:
        sesion["pasos_completados"].append(paso)
    sesion_guardar(sesion)
    log.info(f"  ✔  Paso '{paso}' guardado en sesión.")


def sesion_completada(sesion: dict, paso: str) -> bool:
    return paso in sesion.get("pasos_completados", [])


def sesion_eliminar():
    try:
        if os.path.exists(RUTA_SESION):
            os.remove(RUTA_SESION)
            log.info(f"  Sesión eliminada: {RUTA_SESION}")
    except Exception as e:
        log.warning(f"  No se pudo eliminar la sesión: {e}")

# ─────────────────────────────────────────────────────────────
#  UTILIDADES GENERALES
# ─────────────────────────────────────────────────────────────
pyautogui.FAILSAFE = True
pyautogui.PAUSE    = 0.4


def esperar(segundos: int, mensaje: str):
    log.info(f"{mensaje} – esperando {segundos} seg …")
    for restante in range(segundos, 0, -5):
        mins, segs = divmod(restante, 60)
        print(f"    ⏳  {mins:02d}:{segs:02d} restantes …", end="\r", flush=True)
        time.sleep(min(5, restante))
    print()


def ventana_con_titulo(fragmento: str):
    for w in gw.getAllWindows():
        if fragmento.lower() in w.title.lower():
            return w
    return None


def maximizar_y_enfocar(ventana):
    try:
        ventana.maximize()
        time.sleep(0.8)
        ventana.activate()
        time.sleep(0.8)
    except Exception as e:
        log.warning(f"  No se pudo maximizar la ventana: {e}")


def conectar_excel_com():
    """
    Conecta a Excel vía COM y se asegura de que el libro esté abierto.
    (Misma lógica que ClaroBox_envio_correo.py)

    Estrategia:
      1. Intenta conectarse a una instancia ya en ejecución (GetActiveObject).
         Si el libro ya está abierto allí, listo.
      2. Si no hay instancia activa, crea una nueva con Dispatch y abre el libro.
      3. Si hay instancia pero el libro no está, lo abre en esa misma instancia.
    En todos los casos devuelve (xl, wb) para no tener que buscarlo después.
    """
    if not os.path.exists(ARCHIVO_EXCEL):
        log.error(f"Archivo no encontrado: {ARCHIVO_EXCEL}")
        sys.exit(1)

    TERMINOS = ("CLARO BOX", "BASE CLARO", "CLAROBOX")

    def libro_en_instancia(xl):
        """Devuelve el workbook si ya está abierto en xl, o None."""
        try:
            count = xl.Workbooks.Count
        except Exception:
            return None
        for i in range(1, count + 1):
            try:
                wb = xl.Workbooks(i)
                if any(t in wb.Name.upper() for t in TERMINOS):
                    return wb
            except Exception:
                pass
        return None

    # ── Intento 1: instancia ya existente ────────────────────────
    xl = None
    try:
        xl = win32com.client.GetActiveObject("Excel.Application")
        log.info("  Conectado a instancia de Excel ya existente.")
        wb = libro_en_instancia(xl)
        if wb:
            log.info(f"  Libro encontrado en instancia existente: '{wb.Name}'")
            xl.Visible = True
            return xl, wb
        # Instancia existe pero el libro no está: lo abrimos aquí
        log.info("  Instancia encontrada pero libro no abierto. Abriendo archivo …")
        wb = xl.Workbooks.Open(ARCHIVO_EXCEL)
        log.info(f"  Esperando {ESPERA_ABRIR_EXCEL} seg para que cargue …")
        for restante in range(ESPERA_ABRIR_EXCEL, 0, -5):
            print(f"    ⏳  {restante}s restantes …", end="\r", flush=True)
            time.sleep(min(5, restante))
        print()
        xl.Visible = True
        wb = libro_en_instancia(xl) or wb
        log.info(f"  Libro abierto: '{wb.Name}'")
        return xl, wb
    except Exception:
        pass  # No había instancia activa

    # ── Intento 2: nueva instancia COM ───────────────────────────
    log.info("  No hay instancia de Excel activa. Creando una nueva vía COM …")
    try:
        xl = win32com.client.Dispatch("Excel.Application")
        xl.Visible = True
        wb = xl.Workbooks.Open(ARCHIVO_EXCEL)
        log.info(f"  Esperando {ESPERA_ABRIR_EXCEL} seg para que cargue …")
        for restante in range(ESPERA_ABRIR_EXCEL, 0, -5):
            print(f"    ⏳  {restante}s restantes …", end="\r", flush=True)
            time.sleep(min(5, restante))
        print()
        wb = libro_en_instancia(xl) or wb
        log.info(f"  Libro abierto: '{wb.Name}'")
        return xl, wb
    except Exception as e:
        log.error(f"  No se pudo abrir Excel ni el archivo: {e}")
        sys.exit(1)


def obtener_libro(xl) -> object:
    """Mantiene compatibilidad: busca el libro por fragmento del nombre en una instancia ya conectada."""
    TERMINOS = ("CLARO BOX", "BASE CLARO", "CLAROBOX")
    try:
        for i in range(1, xl.Workbooks.Count + 1):
            wb = xl.Workbooks(i)
            if any(t in wb.Name.upper() for t in TERMINOS):
                return wb
    except Exception as e:
        log.error(f"Error listando workbooks: {e}")
    log.error("No se encontró el libro de Claro Box. Libros abiertos:")
    try:
        for book in xl.Workbooks:
            log.error(f"    - {book.Name}")
    except Exception:
        pass
    sys.exit(1)


# ─────────────────────────────────────────────────────────────
#  LÓGICA DE FECHAS Y HORARIO
# ─────────────────────────────────────────────────────────────
MESES_ES = {
    1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril",
    5: "Mayo",  6: "Junio",   7: "Julio", 8: "Agosto",
    9: "Septiembre", 10: "Octubre", 11: "Noviembre", 12: "Diciembre"
}


def determinar_modo() -> str:
    """
    Retorna 'manana' si la hora actual es >= 16:00,
    de lo contrario retorna 'hoy' (para el envío de las 8 AM).
    """
    hora_actual = datetime.now().hour
    if hora_actual >= 16:
        return "manana"
    return "hoy"


def fecha_para_correo(modo: str) -> tuple:
    """
    Devuelve (fecha_objeto, texto_formateado) según el modo.
    texto_formateado: ej. "22 de Mayo"
    """
    hoy = datetime.now()
    if modo == "manana":
        fecha = hoy + timedelta(days=1)
    else:
        fecha = hoy
    texto = f"{fecha.day} de {MESES_ES[fecha.month]}"
    return fecha, texto


# ─────────────────────────────────────────────────────────────
#  PASO 1 – ABRIR EXCEL (vía COM)
# ─────────────────────────────────────────────────────────────
def abrir_excel(sesion: dict):
    """
    Abre (o reutiliza) el libro de Excel completamente vía COM,
    igual que en ClaroBox_envio_correo.py, evitando 'subprocess.Popen(start ...)'.
    Devuelve (xl, wb) listos para usar en los pasos siguientes.
    """
    if sesion_completada(sesion, "excel_abierto"):
        log.info("PASO 1 ▶  [OMITIDO] Excel ya fue abierto en sesión previa.")
        xl, wb = conectar_excel_com()
        return xl, wb

    log.info("═" * 55)
    log.info("PASO 1 ▶  Conectando a Excel y abriendo libro vía COM …")
    log.info("═" * 55)

    if not os.path.exists(ARCHIVO_EXCEL):
        log.error(f"No se encontró el archivo: {ARCHIVO_EXCEL}")
        sys.exit(1)

    xl, wb = conectar_excel_com()
    log.info(f"  Libro listo: '{wb.Name}'")

    ventana = ventana_con_titulo(FRAGMENTO_VENTANA)
    if ventana:
        maximizar_y_enfocar(ventana)
    else:
        log.warning("  No se encontró la ventana visualmente, pero el libro está conectado vía COM.")

    log.info("Excel abierto correctamente (vía COM).")
    sesion_marcar(sesion, "excel_abierto")
    return xl, wb


# ─────────────────────────────────────────────────────────────
#  PASO 2 – REFRESCAR HOJA Consulta3  (Alt+J, T, F, A)
# ─────────────────────────────────────────────────────────────
def refrescar_consulta3(sesion: dict, wb):
    if sesion_completada(sesion, "consulta3_refrescada"):
        log.info("PASO 2 ▶  [OMITIDO] Consulta3 ya fue refrescada en sesión previa.")
        return

    log.info("═" * 55)
    log.info(f"PASO 2 ▶  Navegando a hoja '{HOJA_CONSULTA}' y refrescando …")
    log.info("═" * 55)

    # Activar la hoja Consulta3 y posicionarse en la celda
    try:
        hoja_consulta = wb.Sheets(HOJA_CONSULTA)
        hoja_consulta.Activate()
        hoja_consulta.Range(CELDA_INICIO).Select()
        log.info(f"  Hoja '{HOJA_CONSULTA}' activada, cursor en {CELDA_INICIO}.")
        time.sleep(1.5)
    except Exception as e:
        log.error(f"  No se pudo activar la hoja '{HOJA_CONSULTA}': {e}")
        log.error("  Hojas disponibles en el libro:")
        for i in range(1, wb.Sheets.Count + 1):
            log.error(f"    - {wb.Sheets(i).Name}")
        sys.exit(1)

    # Enfocar la ventana de Excel
    ventana = ventana_con_titulo(FRAGMENTO_VENTANA)
    if ventana:
        maximizar_y_enfocar(ventana)
    time.sleep(1)

    # Secuencia de teclas: Alt → J → T → F → A
    # (Diseño de tabla → Actualizar → Solo esta conexión)
    log.info("  Enviando Alt → J → T → F → A …")
    pyautogui.keyDown("alt")
    time.sleep(0.4)
    pyautogui.keyUp("alt")
    time.sleep(0.4)
    pyautogui.press("j")
    time.sleep(0.5)
    pyautogui.press("t")
    time.sleep(0.5)
    pyautogui.press("f")
    time.sleep(0.5)
    pyautogui.press("a")
    time.sleep(1)

    log.info("  Comando de refresco enviado.")
    esperar(ESPERA_REFRESH_QUERY, f"Esperando que '{HOJA_CONSULTA}' termine de actualizar")

    log.info(f"Refresco de '{HOJA_CONSULTA}' completado.")
    sesion_marcar(sesion, "consulta3_refrescada")


# ─────────────────────────────────────────────────────────────
#  PASO 3 – IR A HOJA BASE, APLICAR FILTRO Y CAPTURAR TABLA
# ─────────────────────────────────────────────────────────────
def aplicar_filtro_fecha(wb, xl, modo: str, fecha_objetivo):
    """
    Filtra el campo Fecha de TablaDinamica1 en la hoja base.
    Es una PivotTable, por lo tanto se usan PivotItems, NO AutoFilter.

    Oculta todos los PivotItems del campo Fecha y deja visible
    unicamente el que corresponde a fecha_objetivo.
    """
    NOMBRE_PIVOT = "TablaDinámica1"
    CAMPO_FECHA  = "Fecha"

    log.info(f"  Filtrando PivotTable '{NOMBRE_PIVOT}' campo '{CAMPO_FECHA}' "
             f"-> {fecha_objetivo.strftime('%Y-%m-%d')} ...")

    hoja_base = wb.Sheets(HOJA_BASE)
    hoja_base.Activate()
    time.sleep(0.8)

    ventana = ventana_con_titulo(FRAGMENTO_VENTANA)
    if ventana:
        maximizar_y_enfocar(ventana)

    # Obtener la tabla dinamica
    try:
        pt = hoja_base.PivotTables(NOMBRE_PIVOT)
        log.info(f"  Tabla dinamica '{NOMBRE_PIVOT}' encontrada.")
    except Exception as e:
        log.error(f"  No se encontro la tabla dinamica '{NOMBRE_PIVOT}': {e}")
        try:
            for i in range(1, hoja_base.PivotTables().Count + 1):
                log.error(f"    Disponible: {hoja_base.PivotTables(i).Name}")
        except Exception:
            pass
        raise

    # Obtener el campo Fecha
    try:
        campo = pt.PivotFields(CAMPO_FECHA)
    except Exception as e:
        log.error(f"  No se encontro el campo '{CAMPO_FECHA}': {e}")
        raise

    # Formatos posibles del nombre del PivotItem
    formatos = {
        fecha_objetivo.strftime("%Y-%m-%d 00:00:00"),
        fecha_objetivo.strftime("%Y-%m-%d"),
        fecha_objetivo.strftime("%d/%m/%Y"),
        fecha_objetivo.strftime("%m/%d/%Y"),
    }

    total = campo.PivotItems().Count
    log.info(f"  Total PivotItems en Fecha: {total}")

    nombre_objetivo = None
    todos = []

    for i in range(1, total + 1):
        item = campo.PivotItems(i)
        nombre = item.Name
        todos.append(nombre)
        if nombre in formatos:
            nombre_objetivo = nombre
            log.info(f"  Item objetivo encontrado por nombre: '{nombre}'")

    log.info(f"  Items disponibles: {todos}")

    if nombre_objetivo is None:
        log.warning("  No coincidio por nombre. Comparando por valor datetime ...")
        for i in range(1, total + 1):
            item = campo.PivotItems(i)
            try:
                val = item.Value
                if (hasattr(val, 'year') and
                    val.year  == fecha_objetivo.year and
                    val.month == fecha_objetivo.month and
                    val.day   == fecha_objetivo.day):
                    nombre_objetivo = item.Name
                    log.info(f"  Item encontrado por valor: '{nombre_objetivo}'")
                    break
            except Exception:
                pass

    if nombre_objetivo is None:
        raise ValueError(
            f"No se encontro PivotItem para {fecha_objetivo.strftime('%Y-%m-%d')}. "
            f"Items disponibles: {todos}"
        )

    # Ocultar todos menos el objetivo.
    # IMPORTANTE: Excel lanza error si intentas ocultar el unico item visible.
    # Solucion: primero mostrar el objetivo, luego ocultar todos los demas.
    log.info(f"  Mostrando solo '{nombre_objetivo}', ocultando el resto ...")
    wb.Application.ScreenUpdating = False
    try:
        # Paso 1: asegurarse de que el objetivo este visible
        for i in range(1, total + 1):
            item = campo.PivotItems(i)
            if item.Name == nombre_objetivo:
                item.Visible = True
                break

        # Paso 2: ocultar todos los demas (ahora hay al menos uno visible)
        for i in range(1, total + 1):
            item = campo.PivotItems(i)
            if item.Name != nombre_objetivo:
                item.Visible = False

        log.info("  Filtro de tabla dinamica aplicado correctamente.")
    finally:
        wb.Application.ScreenUpdating = True

    time.sleep(ESPERA_FILTRO_APLICAR)
    return True


def posicionar_b7_y_actualizar(wb):
    """
    Se posiciona en la celda B7 de la hoja 'base' y ejecuta la secuencia
    de teclado Alt+J, T, F, 1, Z para actualizar la tabla dinámica.
    Luego espera 2 segundos antes de continuar con la captura.
    """
    log.info("  Posicionando cursor en B7 …")
    try:
        hoja_base = wb.Sheets(HOJA_BASE)
        hoja_base.Activate()
        hoja_base.Range("B7").Select()
        log.info("  Cursor posicionado en B7.")
        time.sleep(0.8)
    except Exception as e:
        log.warning(f"  No se pudo seleccionar B7 vía COM: {e}")

    # Enfocar la ventana para que pyautogui reciba las teclas
    ventana = ventana_con_titulo(FRAGMENTO_VENTANA)
    if ventana:
        maximizar_y_enfocar(ventana)
    time.sleep(0.5)

    # Secuencia: Alt → J → T → F → 1 → Z
    log.info("  Enviando Alt → J → T → F → 1 → Z …")
    pyautogui.keyDown("alt")
    time.sleep(0.3)
    pyautogui.keyUp("alt")
    time.sleep(0.3)
    pyautogui.press("j")
    time.sleep(0.4)
    pyautogui.press("t")
    time.sleep(0.4)
    pyautogui.press("f")
    time.sleep(0.4)
    pyautogui.press("1")
    time.sleep(0.4)
    pyautogui.press("z")
    time.sleep(0.4)

    log.info("  Secuencia Alt+J,T,F,1,Z enviada. Esperando 2 segundos …")
    time.sleep(2)
    log.info("  ✔  Listo. Procediendo a capturar la tabla.")


def capturar_tabla_base(sesion: dict, wb, xl) -> str:
    """
    Va a la hoja 'base', captura la tabla desde la fila 6 hasta el final
    usando el método nativo de Excel (copiar como imagen bitmap).
    """
    if sesion_completada(sesion, "captura_tomada"):
        ruta = sesion.get("ruta_imagen", RUTA_IMAGEN)
        log.info(f"PASO 3 ▶  [OMITIDO] Captura ya existe: {ruta}")
        return ruta

    log.info("═" * 55)
    log.info(f"PASO 3 ▶  Capturando tabla de hoja '{HOJA_BASE}' …")
    log.info("═" * 55)

    hoja_base = wb.Sheets(HOJA_BASE)
    hoja_base.Activate()
    time.sleep(1)

    ventana = ventana_con_titulo(FRAGMENTO_VENTANA)
    if ventana:
        maximizar_y_enfocar(ventana)
    time.sleep(0.8)

    # ── Determinar el rango exacto de la tabla (fila 6 en adelante) ──
    ruta_img = _capturar_rango_tabla(hoja_base, xl)

    sesion["ruta_imagen"] = ruta_img
    sesion_marcar(sesion, "captura_tomada")
    return ruta_img


def _capturar_rango_tabla(hoja, xl) -> str:
    """
    Encuentra la tabla en la hoja 'base' (empieza en fila 6),
    la selecciona de esquina a esquina y la copia como imagen bitmap.
    Guarda la imagen en un archivo PNG.
    """
    log.info("  Buscando límites de la tabla (fila 6 hacia abajo) …")

    try:
        # Encontrar la última fila con datos desde A6
        ultima_fila = hoja.Cells(hoja.Rows.Count, 1).End(-4162).Row  # xlUp = -4162
        ultima_col  = hoja.Cells(6, hoja.Columns.Count).End(-4159).Column  # xlToLeft = -4159

        log.info(f"  Tabla detectada: A6 → {_col_letra(ultima_col)}{ultima_fila}")

        # Seleccionar el rango completo de la tabla (incluyendo encabezados en fila 6)
        rango = hoja.Range(
            hoja.Cells(6, 1),
            hoja.Cells(ultima_fila, ultima_col)
        )
        rango.Select()
        time.sleep(0.5)

        # Copiar como imagen bitmap (equivale a lo que hacías manualmente)
        # xlScreen=1, xlBitmap=2
        rango.CopyPicture(Appearance=1, Format=2)
        log.info("  Rango copiado como imagen bitmap al portapapeles.")
        time.sleep(0.8)

    except Exception as e:
        log.error(f"  No se pudo copiar el rango como imagen: {e}")
        log.info("  Intentando captura de pantalla como alternativa …")
        return _capturar_pantalla_fallback()

    # ── Pegar desde portapapeles y guardar como PNG ──
    try:
        from PIL import ImageGrab
        img = ImageGrab.grabclipboard()
        if img is None:
            log.warning("  El portapapeles no devolvió imagen. Usando captura de pantalla.")
            return _capturar_pantalla_fallback()

        img.save(RUTA_IMAGEN, "PNG")
        log.info(f"  Imagen guardada en: {RUTA_IMAGEN}")
        return RUTA_IMAGEN

    except Exception as e:
        log.error(f"  No se pudo guardar la imagen del portapapeles: {e}")
        return _capturar_pantalla_fallback()


def _capturar_pantalla_fallback() -> str:
    """Captura de pantalla completa como último recurso."""
    log.info("  [Fallback] Tomando captura de pantalla completa …")
    from PIL import ImageGrab
    captura = ImageGrab.grab()
    captura.save(RUTA_IMAGEN, "PNG")
    log.info(f"  Captura guardada en: {RUTA_IMAGEN}")
    return RUTA_IMAGEN


def _col_letra(n: int) -> str:
    """Convierte número de columna a letra (1=A, 2=B, 27=AA, etc.)"""
    resultado = ""
    while n > 0:
        n, resto = divmod(n - 1, 26)
        resultado = chr(65 + resto) + resultado
    return resultado


# ─────────────────────────────────────────────────────────────
#  PASO 4 – ENVIAR CORREO POR OUTLOOK DESKTOP
# ─────────────────────────────────────────────────────────────
def enviar_correo(sesion: dict, ruta_imagen: str, modo: str, fecha_obj: datetime, fecha_texto: str):
    if sesion_completada(sesion, "correo_enviado"):
        log.info("PASO 4 ▶  [OMITIDO] Correo ya fue enviado en sesión previa.")
        return

    log.info("═" * 55)
    log.info("PASO 4 ▶  Enviando correo por Outlook …")
    log.info("═" * 55)

    asunto  = f"RE: Cuentas que incluyen Claro Box para el {fecha_texto}"
    cuerpo  = (
        f"Buen Día,\n\n"
        f"Se relacionan cuentas donde se debe instalar un Claro Box "
        f"el {fecha_texto}.\n\n"
    )

    log.info(f"  Asunto : {asunto}")
    log.info(f"  Cuerpo : {cuerpo[:80]}…")
    log.info(f"  Imagen : {ruta_imagen}")
    log.info(f"  Adjunto: {ARCHIVO_EXCEL}")

    try:
        outlook = win32com.client.Dispatch("Outlook.Application")
        mail = outlook.CreateItem(0)  # 0 = olMailItem
        mail.To      = CORREO_DESTINO
        mail.Subject = asunto

        # ── Construir cuerpo HTML con la imagen embebida ──────────
        # Adjuntamos la imagen como archivo adjunto inline con CID
        attachment = mail.Attachments.Add(ruta_imagen)
        attachment.PropertyAccessor.SetProperty(
            "http://schemas.microsoft.com/mapi/proptag/0x3712001F",  # PR_ATTACH_CONTENT_ID
            "tabla_clarobox"
        )

        mail.HTMLBody = (
            f"<html><body>"
            f"<p>Buen D&iacute;a,</p>"
            f"<p>Se relacionan cuentas donde se debe instalar un Claro Box "
            f"el <b>{fecha_texto}</b>.</p>"
            f"<br>"
            f"<img src='cid:tabla_clarobox' style='max-width:100%;'>"
            f"<br><br>"
            f"<p>Saludos,</p>"
            f"</body></html>"
        )

        # Adjuntar el archivo Excel completo
        if os.path.exists(ARCHIVO_EXCEL):
            mail.Attachments.Add(ARCHIVO_EXCEL)
            log.info(f"  Archivo Excel adjuntado: {os.path.basename(ARCHIVO_EXCEL)}")
        else:
            log.warning(f"  No se encontró el Excel para adjuntar: {ARCHIVO_EXCEL}")

        # Seleccionar la cuenta de envío correcta
        try:
            for account in outlook.Session.Accounts:
                if CORREO_ORIGEN.lower() in account.SmtpAddress.lower():
                    mail.SendUsingAccount = account
                    log.info(f"  Enviando desde: {account.SmtpAddress}")
                    break
        except Exception:
            log.info("  Usando cuenta predeterminada de Outlook.")

        mail.Send()
        log.info(f"  ✔  Correo enviado a: {CORREO_DESTINO}")
        sesion_marcar(sesion, "correo_enviado")

    except Exception as e:
        log.error(f"Error al enviar el correo: {e}")
        log.error("  Verifica que Outlook está abierto y la cuenta está activa.")
        sys.exit(1)


# ─────────────────────────────────────────────────────────────
#  PASO 5 – LIMPIEZA DE IMAGEN TEMPORAL
# ─────────────────────────────────────────────────────────────
def eliminar_imagen(ruta_imagen: str):
    log.info("═" * 55)
    log.info("PASO 5 ▶  Eliminando imagen temporal …")
    log.info("═" * 55)
    try:
        if os.path.exists(ruta_imagen):
            os.remove(ruta_imagen)
            log.info(f"  Imagen eliminada: {ruta_imagen}")
        else:
            log.warning(f"  No se encontró la imagen: {ruta_imagen}")
    except Exception as e:
        log.warning(f"  No se pudo eliminar la imagen: {e}")


# ─────────────────────────────────────────────────────────────
#  MAIN
# ─────────────────────────────────────────────────────────────
def main():
    inicio  = datetime.now()

    # Si el scheduler pasa el modo como argumento, usarlo directamente.
    # De lo contrario, detectar por hora del sistema.
    if len(sys.argv) > 1 and sys.argv[1] in ("hoy", "manana"):
        modo = sys.argv[1]
        log.info(f"  Modo recibido por argumento: {modo}")
    else:
        modo = determinar_modo()
        log.info(f"  Modo detectado por hora: {modo}")

    fecha_obj, fecha_texto = fecha_para_correo(modo)

    log.info("╔" + "═" * 55 + "╗")
    log.info("║   AUTOMATIZACIÓN CLARO BOX – INICIANDO               ║")
    log.info(f"║   {inicio.strftime('%A %d/%m/%Y  %H:%M:%S')}                       ║")
    log.info(f"║   Modo: {'MAÑANA (4 PM)' if modo == 'manana' else 'HOY     (8 AM)'}  →  Fecha: {fecha_texto}        ║")
    log.info("╚" + "═" * 55 + "╝")

    if not os.path.exists(ARCHIVO_EXCEL):
        log.error(f"Archivo no encontrado: {ARCHIVO_EXCEL}")
        log.error("  Verifica la ruta en la variable ARCHIVO_EXCEL.")
        sys.exit(1)

    # Cargar o crear sesión
    log.info("─" * 55)
    log.info("SESIÓN ▶  Cargando estado de sesión …")
    sesion = sesion_cargar()
    log.info("─" * 55)

    try:
        # ── PASO 1: Abrir Excel vía COM ───────────────────────
        xl, wb = abrir_excel(sesion)

        # ── PASO 2: Refrescar Consulta3 con Alt+J,T,F,A ──────
        refrescar_consulta3(sesion, wb)

        # Reconectar COM por si acaso (el refresco puede demorar y perder la referencia)
        xl, wb = conectar_excel_com()

        # ── PASO 3: Ir a hoja 'base', filtrar fecha, capturar ─
        if not sesion_completada(sesion, "captura_tomada"):
            # Activar hoja base
            hoja_base = wb.Sheets(HOJA_BASE)
            hoja_base.Activate()
            time.sleep(1)

            ventana = ventana_con_titulo(FRAGMENTO_VENTANA)
            if ventana:
                maximizar_y_enfocar(ventana)

            # Aplicar filtro de fecha
            aplicar_filtro_fecha(wb, xl, modo, fecha_obj)
            time.sleep(ESPERA_FILTRO_APLICAR)

            # Posicionarse en B7 y ejecutar Alt+J,T,F,1,Z (actualizar tabla dinámica)
            posicionar_b7_y_actualizar(wb)

        # Capturar la tabla
        ruta_img = capturar_tabla_base(sesion, wb, xl)

        # ── PASO 4: Guardar y cerrar Excel antes de adjuntar ──
        if not sesion_completada(sesion, "correo_enviado"):
            log.info("═" * 55)
            log.info("PASO 4 ▶  Guardando y cerrando Excel …")
            log.info("═" * 55)
            try:
                wb.Save()
                log.info("  Libro guardado.")
                time.sleep(2)
                wb.Close(SaveChanges=False)
                log.info("  Libro cerrado.")
                time.sleep(1)
                if xl.Workbooks.Count == 0:
                    xl.Quit()
                    log.info("  Excel cerrado completamente.")
            except Exception as e:
                log.warning(f"  No se pudo cerrar Excel limpiamente: {e}")
            time.sleep(2)

        # ── PASO 5: Enviar correo ─────────────────────────────
        enviar_correo(sesion, ruta_img, modo, fecha_obj, fecha_texto)

        # ── PASO 6: Limpiar imagen temporal ───────────────────
        eliminar_imagen(ruta_img)

    except KeyboardInterrupt:
        log.info("\n[INTERRUMPIDO] Script detenido. La sesión fue guardada.")
        log.info(f"  Puedes retomar ejecutando el script de nuevo.")
        log.info(f"  Pasos completados: {sesion.get('pasos_completados', [])}")
        sys.exit(0)

    fin      = datetime.now()
    duracion = fin - inicio

    # Eliminar sesión solo si todo terminó bien
    sesion_eliminar()

    log.info("╔" + "═" * 55 + "╗")
    log.info("║   ✅  AUTOMATIZACIÓN COMPLETADA EXITOSAMENTE          ║")
    log.info(f"║   Duración total: {str(duracion).split('.')[0].rjust(12)}                   ║")
    log.info("╚" + "═" * 55 + "╝")


if __name__ == "__main__":
    main()