"""
=============================================================
  AUTOMATIZACIÓN BROWNFIELD - OTC R3
  Flujo: Excel refresh → Power BI refresh → Captura → Email
=============================================================
  Requisitos (instalar una sola vez):
    pip install pyautogui pillow pywin32 psutil numpy

  Cómo ejecutar:
    python automatizacion_brownfield.py
=============================================================
"""

import os
import sys
import time
import json
import subprocess
import tempfile
import logging
from datetime import datetime
from pathlib import Path

# ── Dependencias opcionales (se validan al inicio) ───────────
try:
    import pyautogui
    import pygetwindow as gw
    from PIL import ImageGrab
    import win32com.client
    import psutil
except ImportError as e:
    print(f"\n[ERROR] Falta una dependencia: {e}")
    print("Ejecuta:  pip install pyautogui pillow pywin32 psutil pygetwindow numpy")
    sys.exit(1)

# ─────────────────────────────────────────────────────────────
#  CONFIGURACIÓN  –  edita solo este bloque si cambia algo
# ─────────────────────────────────────────────────────────────
CARPETA_BASE  = r"D:\OneDrive - Comunicacion Celular S.A.- Comcel S.A\Escritorio\diana informes de vacaciones"
ARCHIVO_EXCEL = os.path.join(CARPETA_BASE, "INFORME BROWNFIELD.xlsx")
ARCHIVO_PBI   = os.path.join(CARPETA_BASE, "BROWNFIELD.pbix")

CORREO_DESTINO = "diana.aristizabalg@claro.com.co;silvio.restrepot@claro.com.co;JOSEFINA.RIOS@claro.com.co;johan.lopez@claro.com.co;camilo.rodriguez.h@claro.com.co;alvaro.borrero@claro.com.co;juan.espinosa@claro.com.co;38518871@claro.com.co"
CORREO_ORIGEN  = "38518871@claro.com.co"   # cuenta Outlook – solo para enviar el correo
PBI_CUENTA     = "38101643@claro.com.co"   # cuenta Power BI – sesión guardada en .json

# Nombre exacto de la tabla en la hoja DATA (como aparece en "Nombre de la tabla:")
NOMBRE_TABLA_DATA = "Consulta1"

# Tiempos de espera en segundos
ESPERA_ABRIR_EXCEL   = 360   # 5 min
ESPERA_REFRESH_DATA  = 360   # 6 min
ESPERA_GUARDAR_EXCEL = 120   # 2 min
ESPERA_ABRIR_PBI     = 90    # 1.5 min
ESPERA_REFRESH_PBI   = 360   # 6 min

# ── Sesión ────────────────────────────────────────────────────
# El archivo .json se guarda junto al script para fácil acceso.
# Guarda qué pasos ya se completaron, por si el script se
# interrumpe y necesitas retomarlo sin repetir todo desde cero.
CARPETA_TEMP   = tempfile.gettempdir()
RUTA_SESION    = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sesion_brownfield.json")
NOMBRE_IMAGEN  = f"brownfield_captura_{datetime.now().strftime('%Y%m%d_%H%M%S')}.png"
RUTA_IMAGEN    = os.path.join(CARPETA_TEMP, NOMBRE_IMAGEN)

# Pasos posibles de la sesión (en orden)
PASOS = [
    "excel_abierto",
    "data_refrescada",
    "excel_guardado_cerrado",
    "pbi_abierto",
    "pbi_refrescado",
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
        logging.FileHandler(os.path.join(CARPETA_TEMP, "brownfield_log.txt"), encoding="utf-8")
    ]
)
log = logging.getLogger(__name__)

# ─────────────────────────────────────────────────────────────
#  GESTIÓN DE SESIÓN
# ─────────────────────────────────────────────────────────────

def sesion_cargar() -> dict:
    """
    Carga la sesión desde el .json.
    Si no existe o está corrupta, devuelve una sesión vacía nueva.
    Estructura del JSON:
    {
        "fecha_inicio": "2026-05-19 14:30:00",
        "pasos_completados": ["excel_abierto", "data_refrescada"],
        "ruta_imagen": "C:/Temp/brownfield_captura_....png"
    }
    """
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
    """Persiste el estado actual de la sesión en el .json."""
    try:
        with open(RUTA_SESION, "w", encoding="utf-8") as f:
            json.dump(sesion, f, indent=4, ensure_ascii=False)
    except Exception as e:
        log.warning(f"  No se pudo guardar la sesión: {e}")


def sesion_marcar(sesion: dict, paso: str):
    """Marca un paso como completado y lo persiste inmediatamente."""
    if paso not in sesion["pasos_completados"]:
        sesion["pasos_completados"].append(paso)
    sesion_guardar(sesion)
    log.info(f"  ✔  Paso '{paso}' guardado en sesión.")


def sesion_completada(sesion: dict, paso: str) -> bool:
    """Devuelve True si el paso ya fue completado en una ejecución anterior."""
    return paso in sesion.get("pasos_completados", [])


def sesion_eliminar():
    """Borra el .json al finalizar correctamente el flujo completo."""
    try:
        if os.path.exists(RUTA_SESION):
            os.remove(RUTA_SESION)
            log.info(f"  Sesión eliminada: {RUTA_SESION}")
    except Exception as e:
        log.warning(f"  No se pudo eliminar la sesión: {e}")

# ─────────────────────────────────────────────────────────────
#  UTILIDADES
# ─────────────────────────────────────────────────────────────
pyautogui.FAILSAFE = True
pyautogui.PAUSE    = 0.5

def esperar(segundos: int, mensaje: str):
    log.info(f"{mensaje} – esperando {segundos // 60} min {segundos % 60} seg …")
    for restante in range(segundos, 0, -15):
        mins, segs = divmod(restante, 60)
        print(f"    ⏳  {mins:02d}:{segs:02d} restantes …", end="\r", flush=True)
        time.sleep(min(15, restante))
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
        log.warning(f"No se pudo maximizar la ventana: {e}")

# ─────────────────────────────────────────────────────────────
#  PASO 1 – ABRIR EXCEL
# ─────────────────────────────────────────────────────────────
def abrir_excel(sesion: dict):
    if sesion_completada(sesion, "excel_abierto"):
        log.info("PASO 1 ▶  [OMITIDO] Excel ya fue abierto en sesión previa.")
        return

    log.info("═" * 55)
    log.info("PASO 1 ▶  Abriendo Excel …")
    log.info("═" * 55)

    if not os.path.exists(ARCHIVO_EXCEL):
        log.error(f"No se encontró el archivo: {ARCHIVO_EXCEL}")
        sys.exit(1)

    subprocess.Popen(["start", "", ARCHIVO_EXCEL], shell=True)
    esperar(ESPERA_ABRIR_EXCEL, "Esperando que Excel termine de abrir el archivo")

    # Busca la ventana por fragmento para que funcione con cualquier
    # variante del nombre: "INFORME BROWNFIELD.xlsx", "INFORME BROWNFIELD - copia", etc.
    ventana = ventana_con_titulo("INFORME BROWNFIELD")
    if not ventana:
        log.warning("  No se encontró 'INFORME BROWNFIELD'. Listando ventanas abiertas …")
        import pygetwindow as gw
        for w in gw.getAllWindows():
            if w.title.strip():
                log.warning(f"    - {repr(w.title)}")
        log.error("No se encontró la ventana de Excel. Revisa los títulos arriba.")
        sys.exit(1)

    maximizar_y_enfocar(ventana)
    log.info("Excel abierto correctamente.")
    sesion_marcar(sesion, "excel_abierto")

# ─────────────────────────────────────────────────────────────
#  PASO 2 – REFRESH SOLO DE LA HOJA DATA
# ─────────────────────────────────────────────────────────────
def refrescar_hoja_data(sesion: dict):
    if sesion_completada(sesion, "data_refrescada"):
        log.info("PASO 2 ▶  [OMITIDO] DATA ya fue refrescada en sesión previa.")
        return

    log.info("═" * 55)
    log.info("PASO 2 ▶  Refrescando SOLO la hoja DATA en Excel …")
    log.info("═" * 55)

    # Intentar conectar a Excel por COM con reintentos.
    # subprocess.Popen a veces demora unos segundos en registrar
    # la instancia COM aunque la ventana ya sea visible.
    xl = None
    for intento in range(1, 7):
        try:
            xl = win32com.client.GetActiveObject("Excel.Application")
            log.info(f"  Conexión COM a Excel OK (intento {intento}).")
            break
        except Exception:
            log.warning(f"  Intento {intento}/6 – Excel COM no disponible aún, esperando 5 seg …")
            time.sleep(5)

    if xl is None:
        # Último recurso: crear una instancia nueva y abrir el archivo
        log.warning("  GetActiveObject falló. Intentando Dispatch + abrir archivo …")
        try:
            xl = win32com.client.Dispatch("Excel.Application")
            xl.Visible = True
            xl.Workbooks.Open(ARCHIVO_EXCEL)
            time.sleep(10)
            log.info("  Excel abierto vía Dispatch.")
        except Exception as e:
            log.error(f"  No se pudo conectar a Excel de ninguna forma: {e}")
            sys.exit(1)

    wb = None
    for book in xl.Workbooks:
        if "BROWNFIELD" in book.Name.upper():
            wb = book
            break

    if wb is None:
        log.error("No se encontró el libro BROWNFIELD en Excel.")
        log.error("  Libros abiertos:")
        for book in xl.Workbooks:
            log.error(f"    - {book.Name}")
        sys.exit(1)

    # ── MÉTODO 1: Connections del libro (correcto para Power Query) ──
    conexion_encontrada = False
    try:
        log.info(f"  Buscando conexión '{NOMBRE_TABLA_DATA}' en el libro …")
        for i in range(1, wb.Connections.Count + 1):
            conn = wb.Connections(i)
            log.info(f"    Conexión: '{conn.Name}'")
            if NOMBRE_TABLA_DATA.lower() in conn.Name.lower():
                log.info(f"  → Refrescando conexión: {conn.Name}")
                conn.Refresh()
                conexion_encontrada = True
                log.info("  Refresh de conexión enviado correctamente.")
                break

        if not conexion_encontrada:
            log.warning(f"  No se encontró conexión '{NOMBRE_TABLA_DATA}'.")
            log.warning("  Conexiones disponibles:")
            for i in range(1, wb.Connections.Count + 1):
                log.warning(f"    - {wb.Connections(i).Name}")
    except Exception as e:
        log.warning(f"  Método 1 (Connections) falló: {e}")

    # ── MÉTODO 2: ListObject → QueryTable ──
    if not conexion_encontrada:
        try:
            log.info("  Intentando Método 2: ListObject → QueryTable …")
            hoja = wb.Sheets("DATA")
            for j in range(1, hoja.ListObjects.Count + 1):
                tabla = hoja.ListObjects(j)
                if NOMBRE_TABLA_DATA.lower() in tabla.Name.lower():
                    log.info(f"  → Refrescando ListObject: {tabla.Name}")
                    tabla.QueryTable.Refresh(BackgroundQuery=False)
                    conexion_encontrada = True
                    log.info("  Refresh de ListObject enviado correctamente.")
                    break
        except Exception as e:
            log.warning(f"  Método 2 (ListObject) falló: {e}")

    # ── MÉTODO 3: UI con pyautogui ──
    if not conexion_encontrada:
        log.info("  Intentando Método 3: navegación UI con pyautogui …")
        try:
            _refrescar_via_ui(xl, wb)
            conexion_encontrada = True
        except Exception as e:
            log.error(f"  Método 3 (UI) también falló: {e}")
            sys.exit(1)

    esperar(ESPERA_REFRESH_DATA, "Esperando que la consulta DATA termine de actualizar")
    log.info("Refresco de DATA completado.")
    sesion_marcar(sesion, "data_refrescada")


def _refrescar_via_ui(xl, wb):
    log.info("  [UI] Activando hoja DATA …")
    xl.Visible = True
    hoja = wb.Sheets("DATA")
    hoja.Activate()
    hoja.Range("A1").Select()
    time.sleep(1.5)

    ventana = ventana_con_titulo("INFORME BROWNFIELD - copia")
    if ventana:
        maximizar_y_enfocar(ventana)
    time.sleep(1)

    # Alt → J → T → G  =  Diseño de tabla → Actualizar (Office español)
    # Si Office en inglés: Alt → J → T → R
    log.info("  [UI] Enviando Alt → J → T → G (Diseño de tabla → Actualizar) …")
    pyautogui.hotkey("alt")
    time.sleep(0.6)
    pyautogui.press("j")
    time.sleep(0.6)
    pyautogui.press("t")
    time.sleep(0.6)
    pyautogui.press("g")
    time.sleep(2)
    log.info("  [UI] Comando enviado por teclado.")

# ─────────────────────────────────────────────────────────────
#  PASO 3 – GUARDAR Y CERRAR EXCEL
# ─────────────────────────────────────────────────────────────
def guardar_y_cerrar_excel(sesion: dict):
    if sesion_completada(sesion, "excel_guardado_cerrado"):
        log.info("PASO 3 ▶  [OMITIDO] Excel ya fue guardado/cerrado en sesión previa.")
        return

    log.info("═" * 55)
    log.info("PASO 3 ▶  Guardando y cerrando Excel …")
    log.info("═" * 55)

    xl = None
    for intento in range(1, 7):
        try:
            xl = win32com.client.GetActiveObject("Excel.Application")
            break
        except Exception:
            log.warning(f"  Intento {intento}/6 – esperando Excel COM …")
            time.sleep(5)

    if xl is None:
        log.error("No se pudo conectar a Excel para guardar.")
        sys.exit(1)

    try:
        for book in xl.Workbooks:
            if "BROWNFIELD" in book.Name.upper():
                book.Save()
                log.info("  Archivo guardado.")
                esperar(ESPERA_GUARDAR_EXCEL, "Guardando archivo Excel")
                book.Close(SaveChanges=False)
                log.info("  Libro cerrado.")
                break
    except Exception as e:
        log.error(f"Error al guardar/cerrar Excel: {e}")
        sys.exit(1)

    try:
        xl = win32com.client.GetActiveObject("Excel.Application")
        if xl.Workbooks.Count == 0:
            xl.Quit()
    except Exception:
        pass

    log.info("Excel cerrado correctamente.")
    sesion_marcar(sesion, "excel_guardado_cerrado")

# ─────────────────────────────────────────────────────────────
#  PASO 4 – ABRIR POWER BI  (usa sesión para credenciales/estado)
# ─────────────────────────────────────────────────────────────
def abrir_power_bi(sesion: dict):
    if sesion_completada(sesion, "pbi_abierto"):
        log.info("PASO 4 ▶  [OMITIDO] Power BI ya fue abierto en sesión previa.")
        return

    log.info("═" * 55)
    log.info("PASO 4 ▶  Abriendo Power BI …")
    log.info("═" * 55)

    if not os.path.exists(ARCHIVO_PBI):
        log.error(f"No se encontró el archivo: {ARCHIVO_PBI}")
        sys.exit(1)

    subprocess.Popen(["start", "", ARCHIVO_PBI], shell=True)
    esperar(ESPERA_ABRIR_PBI, "Esperando que Power BI cargue el archivo")

    ventana = ventana_con_titulo("BROWNFIELD") or ventana_con_titulo("Power BI Desktop")
    if not ventana:
        log.error("No se encontró la ventana de Power BI.")
        sys.exit(1)

    maximizar_y_enfocar(ventana)

    # ── Restaurar sesión de Power BI ─────────────────────────
    # Si la sesión guardó que la cuenta ya estaba autenticada,
    # se omite el inicio de sesión manual. Si Power BI pide
    # credenciales igual (token expirado), el script lo detecta
    # buscando la ventana de login y la cierra con Escape.
    # ── Sesión Power BI ──────────────────────────────────────
    # La sesión guarda ÚNICAMENTE la cuenta de Power BI (PBI_CUENTA).
    # No tiene relación con la cuenta de Outlook usada para el correo.
    cuenta_guardada = sesion.get("pbi_cuenta", "")
    if cuenta_guardada:
        log.info(f"  Sesión de PBI guardada para: {cuenta_guardada}")
        log.info("  Verificando si Power BI pidió login …")
        time.sleep(3)
        ventana_login = ventana_con_titulo("Iniciar sesión") or ventana_con_titulo("Sign in")
        if ventana_login:
            log.warning("  Power BI pidió credenciales a pesar de la sesión guardada.")
            log.warning("  Cerrando diálogo (inicia sesión manualmente si el refresh falla).")
            pyautogui.press("escape")
            time.sleep(1)
        else:
            log.info("  Power BI cargó sin pedir credenciales. ✔")
    else:
        log.info(f"  Guardando cuenta Power BI en sesión: {PBI_CUENTA}")
        sesion["pbi_cuenta"] = PBI_CUENTA   # solo la cuenta PBI, no la de Outlook
        sesion_guardar(sesion)

    log.info("Power BI abierto correctamente.")
    sesion_marcar(sesion, "pbi_abierto")

# ─────────────────────────────────────────────────────────────
#  PASO 5 – REFRESCAR DATOS EN POWER BI
# ─────────────────────────────────────────────────────────────
def refrescar_power_bi(sesion: dict):
    if sesion_completada(sesion, "pbi_refrescado"):
        log.info("PASO 5 ▶  [OMITIDO] Power BI ya fue refrescado en sesión previa.")
        return

    log.info("═" * 55)
    log.info("PASO 5 ▶  Actualizando datos en Power BI …")
    log.info("═" * 55)

    ventana = ventana_con_titulo("BROWNFIELD") or ventana_con_titulo("Power BI Desktop")
    if ventana:
        maximizar_y_enfocar(ventana)

    time.sleep(1)

    # Clic directo sobre el ícono de Actualizar en el ribbon de Power BI.
    # Coordenadas capturadas manualmente: promedio de 3 mediciones.
    # NOTA: si mueves la ventana o cambias resolución, recaptura las coordenadas.
    PBI_BTN_ACTUALIZAR_X = 537
    PBI_BTN_ACTUALIZAR_Y = 91

    log.info(f"  Haciendo clic en ícono Actualizar ({PBI_BTN_ACTUALIZAR_X}, {PBI_BTN_ACTUALIZAR_Y}) …")
    pyautogui.click(PBI_BTN_ACTUALIZAR_X, PBI_BTN_ACTUALIZAR_Y)
    time.sleep(1)

    log.info("  Clic enviado. Verificando si apareció diálogo de confirmación …")
    time.sleep(3)
    # Si Power BI muestra un diálogo de confirmación, lo cierra con Enter
    pyautogui.press("enter")
    time.sleep(1)

    esperar(ESPERA_REFRESH_PBI, "Esperando que Power BI termine de actualizar todos los datos")
    log.info("Actualización de Power BI completada.")
    sesion_marcar(sesion, "pbi_refrescado")

# ─────────────────────────────────────────────────────────────
#  CALIBRACIÓN – archivo donde se guardan las coordenadas
#  del canvas de Power BI (se genera con calibrar_canvas.py)
# ─────────────────────────────────────────────────────────────
RUTA_CALIBRACION = os.path.join(
    os.path.dirname(os.path.abspath(__file__)), "canvas_coords.json"
)

def cargar_coordenadas_canvas() -> tuple:
    """
    Lee las coordenadas del canvas guardadas por la herramienta
    de calibración (canvas_coords.json).
    Devuelve (left, top, right, bottom) o None si no existen.
    """
    if not os.path.exists(RUTA_CALIBRACION):
        return None
    try:
        with open(RUTA_CALIBRACION, "r", encoding="utf-8") as f:
            datos = json.load(f)
        coords = (datos["left"], datos["top"], datos["right"], datos["bottom"])
        log.info(f"  Coordenadas de canvas cargadas: L={coords[0]} T={coords[1]} R={coords[2]} B={coords[3]}")
        return coords
    except Exception as e:
        log.warning(f"  No se pudieron leer las coordenadas de calibración: {e}")
        return None


# ─────────────────────────────────────────────────────────────
#  PASO 6 – CAPTURAR SOLO EL CANVAS DE POWER BI
#  Usa las coordenadas guardadas por calibrar_canvas.py.
#  Si no existen, captura toda la ventana como fallback.
# ─────────────────────────────────────────────────────────────
def capturar_hoja_brownfield(sesion: dict) -> str:
    # Si ya se tomó captura, reutilizar la ruta guardada en sesión
    if sesion_completada(sesion, "captura_tomada"):
        ruta = sesion.get("ruta_imagen", RUTA_IMAGEN)
        log.info(f"PASO 6 ▶  [OMITIDO] Captura ya existe: {ruta}")
        return ruta

    log.info("═" * 55)
    log.info("PASO 6 ▶  Capturando canvas de Power BI …")
    log.info("═" * 55)

    ventana = ventana_con_titulo("BROWNFIELD") or ventana_con_titulo("Power BI Desktop")
    if not ventana:
        log.error("No se encontró la ventana de Power BI para capturar.")
        sys.exit(1)

    maximizar_y_enfocar(ventana)
    time.sleep(1.5)   # dar tiempo al canvas para renderizar completamente

    coords = cargar_coordenadas_canvas()

    if coords:
        # ── Usar coordenadas calibradas ──────────────────────
        left, top, right, bottom = coords
        log.info(f"  Usando coordenadas calibradas → ({left}, {top}, {right}, {bottom})")
        captura = ImageGrab.grab(bbox=(left, top, right, bottom))
    else:
        # ── Fallback: captura toda la ventana sin ribbon ─────
        log.warning("  No se encontró canvas_coords.json.")
        log.warning("  Ejecuta 'python calibrar_canvas.py' para calibrar el área.")
        log.warning("  Por ahora se captura toda la ventana (puede incluir barras).")
        RIBBON_ALTO = 135
        region = (
            ventana.left,
            ventana.top + RIBBON_ALTO,
            ventana.right,
            ventana.bottom
        )
        captura = ImageGrab.grab(bbox=region)

    log.info(f"  Tamaño de la captura: {captura.size[0]}×{captura.size[1]} px")
    captura.save(RUTA_IMAGEN, "PNG")
    log.info(f"  Captura guardada en: {RUTA_IMAGEN}")

    sesion["ruta_imagen"] = RUTA_IMAGEN
    sesion_marcar(sesion, "captura_tomada")
    return RUTA_IMAGEN

# ─────────────────────────────────────────────────────────────
#  PASO 7 – ENVIAR CORREO POR OUTLOOK DESKTOP
# ─────────────────────────────────────────────────────────────
def enviar_correo(sesion: dict, ruta_imagen: str):
    if sesion_completada(sesion, "correo_enviado"):
        log.info("PASO 7 ▶  [OMITIDO] Correo ya fue enviado en sesión previa.")
        return

    log.info("═" * 55)
    log.info("PASO 7 ▶  Enviando correo por Outlook …")
    log.info("═" * 55)

    fecha_str = datetime.now().strftime("%d/%m/%Y %H:%M")

    try:
        outlook = win32com.client.Dispatch("Outlook.Application")
        mail = outlook.CreateItem(0)
        mail.To      = CORREO_DESTINO
        mail.Subject = f"Seguimiento Migración Brownfield OTC R3 – {fecha_str}"
        mail.Body    = (
            f"Coordial saludo,\n\n"
            f"Seguimiento Migración Brownfield"
            f"el {fecha_str}.\n\n"
            f"Ingreso al informe 👉:  https://app.powerbi.com/links/AUdyiD4DQy?ctid=46bb22b8-4c2c-40ff-8360-7b6334821279&pbi_source=linkShare"
            f"Saludos,"
        )
        mail.Attachments.Add(ruta_imagen)

        try:
            for account in outlook.Session.Accounts:
                if CORREO_ORIGEN.lower() in account.SmtpAddress.lower():
                    mail.SendUsingAccount = account
                    log.info(f"  Enviando desde: {account.SmtpAddress}")
                    break
        except Exception:
            log.info("  Usando cuenta predeterminada de Outlook.")

        mail.Send()
        log.info(f"  Correo enviado a {CORREO_DESTINO}")
        sesion_marcar(sesion, "correo_enviado")

    except Exception as e:
        log.error(f"Error al enviar el correo: {e}")
        log.error("  Verifica que Outlook está abierto y la cuenta está activa.")
        sys.exit(1)

# ─────────────────────────────────────────────────────────────
#  PASO 8 – ELIMINAR IMAGEN TEMPORAL
# ─────────────────────────────────────────────────────────────
def eliminar_imagen(ruta_imagen: str):
    log.info("═" * 55)
    log.info("PASO 8 ▶  Eliminando imagen temporal …")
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
    inicio = datetime.now()
    log.info("╔" + "═" * 53 + "╗")
    log.info("║   AUTOMATIZACIÓN BROWNFIELD OTC R3 – INICIANDO    ║")
    log.info(f"║   {inicio.strftime('%A %d/%m/%Y  %H:%M:%S')}                    ║")
    log.info("╚" + "═" * 53 + "╝")

    for archivo in [ARCHIVO_EXCEL, ARCHIVO_PBI]:
        if not os.path.exists(archivo):
            log.error(f"Archivo no encontrado: {archivo}")
            sys.exit(1)

    # ── Cargar (o crear) la sesión ────────────────────────────
    log.info("─" * 55)
    log.info("SESIÓN ▶  Cargando estado de sesión …")
    log.info(f"  Archivo de sesión: {RUTA_SESION}")
    sesion = sesion_cargar()
    log.info("─" * 55)

    try:
        # ── Excel ──────────────────────────────────────────────
        abrir_excel(sesion)
        refrescar_hoja_data(sesion)
        guardar_y_cerrar_excel(sesion)

        # ── Power BI ───────────────────────────────────────────
        abrir_power_bi(sesion)        # aquí se lee/escribe la cuenta en sesión
        refrescar_power_bi(sesion)
        ruta_img = capturar_hoja_brownfield(sesion)

        # ── Correo + limpieza ──────────────────────────────────
        enviar_correo(sesion, ruta_img)
        eliminar_imagen(ruta_img)

    except KeyboardInterrupt:
        log.info("\n[INTERRUMPIDO] Script detenido. La sesión fue guardada.")
        log.info(f"  Puedes retomar ejecutando el script de nuevo.")
        log.info(f"  Pasos completados: {sesion.get('pasos_completados', [])}")
        sys.exit(0)

    fin = datetime.now()
    duracion = fin - inicio

    # ── Eliminar la sesión solo si todo terminó bien ──────────
    sesion_eliminar()

    log.info("╔" + "═" * 53 + "╗")
    log.info("║   ✅  AUTOMATIZACIÓN COMPLETADA EXITOSAMENTE       ║")
    log.info(f"║   Duración total: {str(duracion).split('.')[0].rjust(10)}                       ║")
    log.info("╚" + "═" * 53 + "╝")

if __name__ == "__main__":
    main()