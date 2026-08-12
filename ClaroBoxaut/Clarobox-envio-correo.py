"""
=============================================================
  CLARO BOX – ENVÍO DE CORREO MANUAL (sin esperar horario)
=============================================================
  Úsalo para probar o para reenviar el correo cuando quieras,
  sin necesidad de refrescar el Excel ni esperar las horas.

  El script:
    1. Abre el Excel (si no está ya abierto)
    2. Va a la hoja 'base' y aplica el filtro de fecha
    3. Captura la tabla como imagen bitmap
    4. Envía el correo con la imagen en el cuerpo y el Excel adjunto

  Cómo ejecutar:
    python ClaroBox_envio_correo.py          ← te pregunta el modo
    python ClaroBox_envio_correo.py hoy      ← fuerza fecha de hoy
    python ClaroBox_envio_correo.py manana   ← fuerza fecha de mañana

  Requisitos:
    pip install pyautogui pillow pywin32 psutil pygetwindow
=============================================================
"""

import os
import sys
import time
import logging
import tempfile
import subprocess
from datetime import datetime, timedelta

# ── Dependencias ─────────────────────────────────────────────
try:
    import pyautogui
    import pygetwindow as gw
    from PIL import ImageGrab
    import win32com.client
    import psutil
except ImportError as e:
    print(f"\n[ERROR] Falta una dependencia: {e}")
    print("Ejecuta:  pip install pyautogui pillow pywin32 psutil pygetwindow")
    sys.exit(1)

# ─────────────────────────────────────────────────────────────
#  CONFIGURACIÓN  –  edita solo este bloque si cambia algo
# ─────────────────────────────────────────────────────────────
CARPETA_BASE  = r"D:\OneDrive - Comunicacion Celular S.A.- Comcel S.A\Escritorio\AutsAndres\ClaroBoxaut"
ARCHIVO_EXCEL = os.path.join(CARPETA_BASE, "BASE CLARO BOX (1).xlsx")

CORREO_DESTINO = "38518871@claro.com.co;diana.aristizabalg@claro.com.co;d.garciav@ccicsa.com.mx;c.duranr@tabascooc.com;sara.avila@grupoconectar.co;randy.aguilar@grupoconectar.co;edgar.ruiz.s@claro.com.co;javier.rios@claro.com.co;o.morenop@tabascooc.com;nicolas.pulgarin@grupoconectar.co;e.guzmanme@tabascooc.com;gonzalezmel@ccicsa.com.mx;jhon.avila@grupoconectar.co;jean.cuartas@grupoconectar.co;john.ramirez@claro.com.co;oscar.guacheta@claro.com.co;francisco.fierro@claro.com.co;edinson.reyes@claro.com.co;johan.lopez@claro.com.co;juan.espinosa@claro.com.co;angela.lopez@claro.com.co"  # Separar con ; para varios destinatarios
CORREO_ORIGEN  = "38518871@claro.com.co"

HOJA_BASE         = "base"
FRAGMENTO_VENTANA = "BASE CLARO BOX"
ESPERA_ABRIR_EXCEL  = 20   # segundos para que Excel cargue si no estaba abierto
HOJA_CONSULTA       = "Consulta3"  # hoja que se refresca antes de filtrar
ESPERA_REFRESH      = 50   # segundos esperando que Consulta3 termine de actualizar
CELDA_INICIO        = "A2"  # celda donde posicionarse antes de refrescar

# ─────────────────────────────────────────────────────────────
#  LOGGING
# ─────────────────────────────────────────────────────────────
LOG_PATH = os.path.join(tempfile.gettempdir(), "clarobox_envio_manual.txt")

logging.basicConfig(
    level=logging.INFO,
    format="[%(asctime)s]  %(message)s",
    datefmt="%H:%M:%S",
    handlers=[
        logging.StreamHandler(sys.stdout),
        logging.FileHandler(LOG_PATH, encoding="utf-8")
    ]
)
log = logging.getLogger(__name__)

# ─────────────────────────────────────────────────────────────
#  MESES EN ESPAÑOL
# ─────────────────────────────────────────────────────────────
MESES_ES = {
    1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril",
    5: "Mayo",  6: "Junio",   7: "Julio", 8: "Agosto",
    9: "Septiembre", 10: "Octubre", 11: "Noviembre", 12: "Diciembre"
}

# ─────────────────────────────────────────────────────────────
#  UTILIDADES
# ─────────────────────────────────────────────────────────────
pyautogui.FAILSAFE = True
pyautogui.PAUSE    = 0.4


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
    except Exception:
        pass


def conectar_excel_com():
    """
    Conecta a Excel vía COM y se asegura de que el libro esté abierto.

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


def obtener_libro(xl):
    """Mantiene compatibilidad con el resto del código; ahora conectar_excel_com ya devuelve wb."""
    TERMINOS = ("CLARO BOX", "BASE CLARO", "CLAROBOX")
    try:
        for i in range(1, xl.Workbooks.Count + 1):
            wb = xl.Workbooks(i)
            if any(t in wb.Name.upper() for t in TERMINOS):
                return wb
    except Exception as e:
        log.error(f"Error listando workbooks: {e}")
    log.error("No se encontró el libro de Claro Box.")
    sys.exit(1)


def col_letra(n: int) -> str:
    resultado = ""
    while n > 0:
        n, resto = divmod(n - 1, 26)
        resultado = chr(65 + resto) + resultado
    return resultado

# ─────────────────────────────────────────────────────────────
#  SELECCIÓN DE MODO INTERACTIVA
# ─────────────────────────────────────────────────────────────

def elegir_modo() -> str:
    """
    Permite al usuario elegir el modo si no se pasó por argumento.
    Devuelve 'hoy' o 'manana'.
    """
    print()
    print("=" * 50)
    print("  ¿Para qué fecha quieres enviar el correo?")
    print("=" * 50)
    print("  [1]  Hoy     →  fecha actual")
    print("  [2]  Mañana  →  fecha del día siguiente")
    print("=" * 50)

    while True:
        opcion = input("  Elige (1 o 2): ").strip()
        if opcion == "1":
            return "hoy"
        elif opcion == "2":
            return "manana"
        else:
            print("  Opción inválida. Escribe 1 o 2.")


def fecha_para_correo(modo: str) -> tuple:
    hoy = datetime.now()
    fecha = hoy if modo == "hoy" else hoy + timedelta(days=1)
    texto = f"{fecha.day} de {MESES_ES[fecha.month]}"
    return fecha, texto

# ─────────────────────────────────────────────────────────────
#  ABRIR EXCEL SI NO ESTÁ ABIERTO
# ─────────────────────────────────────────────────────────────

def asegurar_excel_abierto():
    """
    Ya no abre Excel con subprocess.
    La conexión y apertura del libro se hacen completamente vía COM
    en conectar_excel_com(), para evitar que COM vea una instancia vacía.
    """
    log.info("  Apertura del archivo delegada a COM (siguiente paso).")

# ─────────────────────────────────────────────────────────────
#  APLICAR FILTRO DE FECHA EN HOJA BASE
# ─────────────────────────────────────────────────────────────

def aplicar_filtro_pivot(wb, fecha_objetivo):
    """
    Filtra el campo Fecha de TablaDinamica1 en la hoja base (PivotTable).
    Oculta todos los PivotItems del campo Fecha y deja visible solo el objetivo.
    """
    NOMBRE_PIVOT = "TablaDinámica1"
    CAMPO_FECHA  = "Fecha"

    log.info(f"  Filtrando PivotTable '{NOMBRE_PIVOT}' campo '{CAMPO_FECHA}' "
             f"-> {fecha_objetivo.strftime('%Y-%m-%d')} ...")

    hoja = wb.Sheets(HOJA_BASE)
    hoja.Activate()
    time.sleep(0.8)

    ventana = ventana_con_titulo(FRAGMENTO_VENTANA)
    if ventana:
        maximizar_y_enfocar(ventana)

    # Obtener la tabla dinamica
    try:
        pt = hoja.PivotTables(NOMBRE_PIVOT)
        log.info(f"  Tabla dinamica '{NOMBRE_PIVOT}' encontrada.")
    except Exception as e:
        log.error(f"  No se encontro la tabla dinamica '{NOMBRE_PIVOT}': {e}")
        try:
            for i in range(1, hoja.PivotTables().Count + 1):
                log.error(f"    Disponible: {hoja.PivotTables(i).Name}")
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

    time.sleep(2)


# ─────────────────────────────────────────────────────────────
#  CAPTURAR TABLA (fila 6 en adelante, esquina a esquina)
# ─────────────────────────────────────────────────────────────

def capturar_tabla(wb) -> str:
    log.info("  Capturando tabla de la hoja 'base' …")

    hoja = wb.Sheets(HOJA_BASE)
    hoja.Activate()
    time.sleep(0.8)

    ventana = ventana_con_titulo(FRAGMENTO_VENTANA)
    if ventana:
        maximizar_y_enfocar(ventana)
    time.sleep(0.5)

    nombre_img = f"clarobox_manual_{datetime.now().strftime('%Y%m%d_%H%M%S')}.png"
    ruta_img   = os.path.join(tempfile.gettempdir(), nombre_img)

    try:
        # Detectar última fila y columna con datos desde fila 6
        ultima_fila = hoja.Cells(hoja.Rows.Count, 1).End(-4162).Row   # xlUp
        ultima_col  = hoja.Cells(6, hoja.Columns.Count).End(-4159).Column  # xlToLeft

        log.info(f"  Rango detectado: A6 → {col_letra(ultima_col)}{ultima_fila}")

        rango = hoja.Range(
            hoja.Cells(6, 1),
            hoja.Cells(ultima_fila, ultima_col)
        )
        rango.Select()
        time.sleep(0.5)

        # Copiar como imagen bitmap (Appearance=1=xlScreen, Format=2=xlBitmap)
        rango.CopyPicture(Appearance=1, Format=2)
        log.info("  Rango copiado como imagen bitmap.")
        time.sleep(0.8)

        img = ImageGrab.grabclipboard()
        if img is None:
            raise ValueError("El portapapeles no devolvió imagen.")

        img.save(ruta_img, "PNG")
        log.info(f"  Imagen guardada: {ruta_img}")
        return ruta_img

    except Exception as e:
        log.warning(f"  Captura por CopyPicture falló: {e}. Usando captura de pantalla …")
        captura = ImageGrab.grab()
        captura.save(ruta_img, "PNG")
        log.info(f"  Captura de pantalla guardada: {ruta_img}")
        return ruta_img

# ─────────────────────────────────────────────────────────────
#  GUARDAR Y CERRAR EXCEL  (necesario antes de adjuntar)
# ─────────────────────────────────────────────────────────────

def guardar_y_cerrar_excel(xl, wb):
    """
    Guarda el libro y cierra Excel para que Outlook pueda adjuntarlo.
    Si el cierre falla, al menos intenta liberar el lock del archivo.
    """
    log.info("  Guardando y cerrando Excel …")
    try:
        wb.Save()
        log.info("  Libro guardado.")
        time.sleep(2)
        wb.Close(SaveChanges=False)
        log.info("  Libro cerrado.")
        time.sleep(1)
    except Exception as e:
        log.warning(f"  No se pudo cerrar el libro normalmente: {e}")

    # Cerrar la aplicación Excel si no quedan más libros abiertos
    try:
        if xl.Workbooks.Count == 0:
            xl.Quit()
            log.info("  Excel cerrado completamente.")
        else:
            log.info(f"  Quedan {xl.Workbooks.Count} libro(s) abierto(s) en Excel. No se cierra la app.")
    except Exception as e:
        log.warning(f"  No se pudo cerrar Excel: {e}")

    time.sleep(2)   # pausa extra para que el SO libere el lock del archivo

# ─────────────────────────────────────────────────────────────
#  ENVIAR CORREO
# ─────────────────────────────────────────────────────────────

def enviar_correo(ruta_imagen: str, fecha_texto: str):
    log.info("  Enviando correo …")

    asunto = f"RE: Cuentas que incluyen Claro Box para el {fecha_texto}"

    try:
        outlook    = win32com.client.Dispatch("Outlook.Application")
        mail       = outlook.CreateItem(0)
        mail.To    = CORREO_DESTINO
        mail.Subject = asunto

        # Imagen embebida en el cuerpo (CID)
        attachment = mail.Attachments.Add(ruta_imagen)
        attachment.PropertyAccessor.SetProperty(
            "http://schemas.microsoft.com/mapi/proptag/0x3712001F",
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

        # Adjuntar el Excel completo
        if os.path.exists(ARCHIVO_EXCEL):
            mail.Attachments.Add(ARCHIVO_EXCEL)
            log.info(f"  Excel adjuntado: {os.path.basename(ARCHIVO_EXCEL)}")
        else:
            log.warning(f"  Excel no encontrado para adjuntar: {ARCHIVO_EXCEL}")

        # Usar la cuenta correcta de Outlook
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
        log.info(f"  ✔  Asunto: {asunto}")

    except Exception as e:
        log.error(f"  Error al enviar el correo: {e}")
        log.error("  Verifica que Outlook esté abierto y la cuenta esté activa.")
        sys.exit(1)


def eliminar_imagen(ruta: str):
    try:
        if os.path.exists(ruta):
            os.remove(ruta)
            log.info(f"  Imagen temporal eliminada: {ruta}")
    except Exception as e:
        log.warning(f"  No se pudo eliminar la imagen: {e}")

# ─────────────────────────────────────────────────────────────
#  REFRESCAR CONSULTA3  (Alt → J → T → F → A)
# ─────────────────────────────────────────────────────────────

def refrescar_consulta3(xl, wb):
    """
    Activa la hoja Consulta3, se posiciona en CELDA_INICIO y envía
    la secuencia de teclas Alt J T F A para actualizar solo esa consulta.
    Luego espera ESPERA_REFRESH segundos a que termine.
    """
    log.info(f"  Activando hoja '{HOJA_CONSULTA}' y refrescando ...")

    try:
        hoja = wb.Sheets(HOJA_CONSULTA)
        hoja.Activate()
        hoja.Range(CELDA_INICIO).Select()
        log.info(f"  Hoja '{HOJA_CONSULTA}' activa, cursor en {CELDA_INICIO}.")
        time.sleep(1.5)
    except Exception as e:
        log.error(f"  No se pudo activar '{HOJA_CONSULTA}': {e}")
        hojas = [wb.Sheets(i).Name for i in range(1, wb.Sheets.Count + 1)]
        log.error(f"  Hojas disponibles: {hojas}")
        raise

    # Enfocar la ventana de Excel antes de enviar teclas
    ventana = ventana_con_titulo(FRAGMENTO_VENTANA)
    if ventana:
        maximizar_y_enfocar(ventana)
    time.sleep(1)

    # Secuencia: Alt (soltar) → J → T → F → A
    # (Diseño de tabla → Actualizar → Solo esta conexión)
    log.info("  Enviando Alt J T F A ...")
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

    log.info(f"  Comando enviado. Esperando {ESPERA_REFRESH} seg a que termine ...")
    for restante in range(ESPERA_REFRESH, 0, -5):
        mins, segs = divmod(restante, 60)
        print(f"    ⏳  {mins:02d}:{segs:02d} restantes ...", end="\r", flush=True)
        time.sleep(min(5, restante))
    print()
    log.info(f"  '{HOJA_CONSULTA}' actualizada.")


# ─────────────────────────────────────────────────────────────
#  MAIN
# ─────────────────────────────────────────────────────────────

def main():
    inicio = datetime.now()

    log.info("╔" + "═" * 55 + "╗")
    log.info("║   📧  ENVÍO MANUAL CLARO BOX – INICIANDO              ║")
    log.info(f"║   {inicio.strftime('%A %d/%m/%Y  %H:%M:%S')}                       ║")
    log.info("╚" + "═" * 55 + "╝")

    # ── Determinar modo ───────────────────────────────────────
    if len(sys.argv) > 1 and sys.argv[1] in ("hoy", "manana"):
        modo = sys.argv[1]
        log.info(f"  Modo por argumento: {modo}")
    else:
        modo = elegir_modo()

    fecha_obj, fecha_texto = fecha_para_correo(modo)
    etiqueta = "HOY" if modo == "hoy" else "MAÑANA"
    log.info(f"  Fecha seleccionada [{etiqueta}]: {fecha_obj.strftime('%Y-%m-%d')} → '{fecha_texto}'")

    # ── Conectar COM y abrir libro ────────────────────────────
    log.info("─" * 55)
    log.info("PASO 1 ▶  Conectando a Excel y abriendo libro …")
    xl, wb = conectar_excel_com()
    log.info(f"  Libro listo: '{wb.Name}'")

    # ── Refrescar Consulta3 ──────────────────────────────────
    log.info("─" * 55)
    log.info("PASO 2 ▶  Refrescando hoja Consulta3 ...")
    refrescar_consulta3(xl, wb)

    # Reconectar COM tras el refresco (puede tardar y perder la referencia)
    xl, wb = conectar_excel_com()

    # ── Aplicar filtro de fecha en hoja base ──────────────────
    log.info("─" * 55)
    log.info("PASO 3 ▶  Aplicando filtro de fecha en tabla dinámica ...")
    aplicar_filtro_pivot(wb, fecha_obj)

    # ── Capturar la tabla ─────────────────────────────────────
    log.info("─" * 55)
    log.info("PASO 4 ▶  Capturando tabla ...")
    ruta_img = capturar_tabla(wb)

    # ── Guardar y cerrar Excel ANTES de adjuntar ──────────────
    # Outlook no puede adjuntar el archivo si Excel lo tiene abierto
    log.info("─" * 55)
    log.info("PASO 5 ▶  Guardando y cerrando Excel ...")
    guardar_y_cerrar_excel(xl, wb)

    # ── Enviar correo ─────────────────────────────────────────
    log.info("─" * 55)
    log.info("PASO 6 ▶  Enviando correo ...")
    enviar_correo(ruta_img, fecha_texto)

    # ── Limpiar imagen temporal ───────────────────────────────
    eliminar_imagen(ruta_img)

    fin = datetime.now()
    log.info("╔" + "═" * 55 + "╗")
    log.info("║   ✅  ENVÍO COMPLETADO EXITOSAMENTE                   ║")
    log.info(f"║   Duración: {str(fin - inicio).split('.')[0].rjust(12)}                          ║")
    log.info("╚" + "═" * 55 + "╝")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        log.info("\n[INTERRUMPIDO]  Script detenido manualmente.")
        sys.exit(0)