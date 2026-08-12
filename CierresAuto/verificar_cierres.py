"""
Automatización de verificación de cierres por tipo de trabajo.
Refresca el Excel en segundo plano via COM y verifica fechas en cada hoja.
Al finalizar, genera el reporte y envía un correo por Outlook.

INTEGRACIÓN CON EL DASHBOARD:
  - El script termina con exit code 0 cuando la verificación está lista.
  - El agente detecta que el script requiere confirmación y muestra los botones
    "Enviar correo" / "Reejecutar sin enviar" en el panel web.
  - Si el usuario confirma el envío, el agente llama a este script con el
    argumento --enviar-correo, que solo ejecuta la función enviar_correo_outlook().
  - Como el envío está embebido y el agente maneja el flujo, este script
    imprime [LISTO_PARA_CORREO] al final para indicar que está en espera.
"""

import os
import sys
import time
import json
import datetime
import logging
import subprocess

# ─────────────────────────────────────────────
# INSTALACIÓN AUTOMÁTICA DE DEPENDENCIAS
# ─────────────────────────────────────────────
def instalar_si_falta(paquete, import_name=None):
    import subprocess
    nombre = import_name or paquete
    try:
        __import__(nombre)
    except ImportError:
        subprocess.check_call(
            [sys.executable, "-m", "pip", "install", paquete, "--quiet"],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL
        )

instalar_si_falta("pywin32", "win32com")

import win32com.client
import pythoncom

# ─────────────────────────────────────────────
# CONFIGURACIÓN
# ─────────────────────────────────────────────
RUTA_EXCEL = r"D:\OneDrive - Comunicacion Celular S.A.- Comcel S.A\Escritorio\cierres X tipo de trabajo.xlsx"

RUTA_RESULTADO_JSON = os.path.join(
    os.path.dirname(os.path.abspath(__file__)), "resultado_cierres.json"
)

# Correo
REMITENTE       = "38518871@claro.com.co"
ASUNTO_TEMPLATE = "Verificación de Cierres — {fecha}"
DESTINATARIOS   = [
    "diana.aristizabalg@claro.com.co",
]

LOG_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "logs")
os.makedirs(LOG_DIR, exist_ok=True)
LOG_FILE = os.path.join(LOG_DIR, f"verificacion_{datetime.date.today().strftime('%Y%m%d')}.txt")

TIEMPO_MAX_REFRESH  = 360   # segundos máximos esperando refresh (6 min)
TIEMPO_POLL         = 5     # cada cuántos segundos verifica si terminó
TIEMPO_POST_REFRESH = 10    # segundos extra tras confirmar que terminó

# ─────────────────────────────────────────────
# LOGGING
# ─────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(message)s",
    datefmt="%H:%M:%S",
    handlers=[
        logging.FileHandler(LOG_FILE, encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ]
)
log = logging.getLogger(__name__)


# ─────────────────────────────────────────────
# FECHAS ESPERADAS
# ─────────────────────────────────────────────
def obtener_fechas_esperadas() -> list:
    """
    Lunes  → viernes + sábado + domingo anteriores
    Mar-Vie → solo el día anterior
    """
    hoy = datetime.date.today()
    dia = hoy.weekday()  # 0=lunes
    if dia == 0:
        return [hoy - datetime.timedelta(days=d) for d in (1, 2, 3)]
    return [hoy - datetime.timedelta(days=1)]


# ─────────────────────────────────────────────
# ABRIR EXCEL EN SEGUNDO PLANO
# ─────────────────────────────────────────────
def abrir_excel_oculto(ruta: str):
    """Abre Excel completamente oculto. Retorna (excel_app, workbook)."""
    pythoncom.CoInitialize()
    excel = win32com.client.DispatchEx("Excel.Application")  # DispatchEx = nueva instancia
    excel.Visible          = False
    excel.DisplayAlerts    = False
    excel.ScreenUpdating   = False
    excel.EnableEvents     = False
    wb = excel.Workbooks.Open(
        ruta,
        UpdateLinks=False,
        ReadOnly=False
    )
    log.info(f"Excel abierto en segundo plano: {os.path.basename(ruta)}")
    return excel, wb


# ─────────────────────────────────────────────
# REFRESH ALL + ESPERAR QUE TERMINE
# ─────────────────────────────────────────────
def esta_refrescando(wb) -> bool:
    """Devuelve True si alguna conexión/query sigue actualizándose."""
    try:
        for conn in wb.Connections:
            try:
                if conn.OLEDBConnection.Refreshing:
                    return True
            except Exception:
                pass
            try:
                if conn.ODBCConnection.Refreshing:
                    return True
            except Exception:
                pass
        for ws in wb.Sheets:
            try:
                for qt in ws.QueryTables:
                    if qt.Refreshing:
                        return True
            except Exception:
                pass
        return False
    except Exception:
        return False


def refresh_y_esperar(excel, wb) -> bool:
    """
    Lanza Refresh All y bloquea hasta que todas las conexiones terminen.
    Retorna True si terminó bien, False si se agotó el tiempo.
    """
    log.info("Lanzando Refresh All (esto tarda entre 2 y 5 minutos)...")

    try:
        wb.RefreshAll()
    except Exception as e:
        log.warning(f"RefreshAll lanzó excepción (puede ser normal): {e}")

    time.sleep(8)

    inicio = time.time()
    intentos_sin_query = 0

    while time.time() - inicio < TIEMPO_MAX_REFRESH:
        if esta_refrescando(wb):
            intentos_sin_query = 0
            elapsed = int(time.time() - inicio)
            log.info(f"  Refrescando... ({elapsed}s transcurridos)")
            time.sleep(TIEMPO_POLL)
        else:
            intentos_sin_query += 1
            if intentos_sin_query >= 3:
                elapsed = int(time.time() - inicio)
                log.info(f"  Refresh completado en ~{elapsed}s")
                break
            time.sleep(2)
    else:
        log.error(f"Refresh no terminó en {TIEMPO_MAX_REFRESH}s — continuando de todas formas.")
        return False

    time.sleep(TIEMPO_POST_REFRESH)
    return True


# ─────────────────────────────────────────────
# LEER COLUMNA
# ─────────────────────────────────────────────
def encontrar_columna(ws, nombre_col: str):
    """Busca encabezado en las primeras 5 filas. Retorna (col_idx, fila_enc) o (None, None)."""
    nombre_col_lower = nombre_col.strip().lower()
    for fila in range(1, 6):
        for col in range(1, 30):
            val = ws.Cells(fila, col).Value
            if val and str(val).strip().lower() == nombre_col_lower:
                return col, fila
    return None, None


def leer_valores_columna(ws, col_idx: int, fila_enc: int, max_filas: int = 2000) -> list:
    """Lee valores de la columna desde fila_enc+1. Para al encontrar 5 vacías seguidas."""
    valores = []
    vacias_consecutivas = 0
    for fila in range(fila_enc + 1, fila_enc + max_filas):
        val = ws.Cells(fila, col_idx).Value
        if val is None or str(val).strip() == "":
            vacias_consecutivas += 1
            if vacias_consecutivas >= 5:
                break
        else:
            vacias_consecutivas = 0
            valores.append(val)
    return valores


# ─────────────────────────────────────────────
# NORMALIZACIÓN DE FECHAS
# ─────────────────────────────────────────────
def normalizar_fecha(val) -> datetime.date | None:
    """Convierte cualquier valor de celda Excel a datetime.date."""
    if val is None:
        return None
    if hasattr(val, 'year'):
        try:
            return datetime.date(val.year, val.month, val.day)
        except Exception:
            return None
    if isinstance(val, str):
        val = val.strip()
        for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%Y/%m/%d", "%m/%d/%Y"):
            try:
                return datetime.datetime.strptime(val, fmt).date()
            except ValueError:
                pass
        return None
    if isinstance(val, (int, float)) and 30000 < val < 80000:
        try:
            return (datetime.date(1899, 12, 30) + datetime.timedelta(days=int(val)))
        except Exception:
            return None
    return None


def normalizar_fecha_marcaciones(val) -> datetime.date | None:
    """Convierte YYYYMMDD (número o string) a datetime.date."""
    if val is None:
        return None
    s = str(int(val)) if isinstance(val, float) else str(val).strip()
    if len(s) == 8 and s.isdigit():
        try:
            return datetime.datetime.strptime(s, "%Y%m%d").date()
        except ValueError:
            pass
    return normalizar_fecha(val)


# ─────────────────────────────────────────────
# VERIFICACIÓN POR HOJA
# ─────────────────────────────────────────────
def verificar_hoja(ws, nombre_hoja: str, nombre_col: str,
                   fechas_esperadas: list, es_marcaciones: bool = False) -> dict:
    hoy = datetime.date.today()
    resultado = {
        "hoja": nombre_hoja,
        "estado": "CORRECTO",
        "detalle": "",
        "primera_fecha": None,
        "fechas_ok": [],
        "fechas_faltantes": [],
    }

    col_idx, fila_enc = encontrar_columna(ws, nombre_col)
    if col_idx is None:
        resultado["estado"] = "ERROR"
        resultado["detalle"] = (
            f"No se encontró la columna '{nombre_col}'. "
            "Verifica que el nombre sea exacto (mayúsculas/minúsculas)."
        )
        return resultado

    valores = leer_valores_columna(ws, col_idx, fila_enc)
    if not valores:
        resultado["estado"] = "ERROR"
        resultado["detalle"] = (
            f"La columna '{nombre_col}' está vacía después del refresh. "
            "Es posible que el query no haya cargado datos."
        )
        return resultado

    norm = normalizar_fecha_marcaciones if es_marcaciones else normalizar_fecha
    fechas_tabla = [norm(v) for v in valores]
    fechas_tabla = [f for f in fechas_tabla if f is not None]

    if not fechas_tabla:
        resultado["estado"] = "ERROR"
        resultado["detalle"] = (
            f"No se pudieron interpretar las fechas en '{nombre_col}'. "
            f"Valor de ejemplo: {valores[0]!r}"
        )
        return resultado

    primera = fechas_tabla[0]
    resultado["primera_fecha"] = primera

    fmt = "%Y%m%d" if es_marcaciones else "%d/%m/%Y"

    if primera == hoy:
        resultado["estado"] = "INCORRECTO"
        resultado["detalle"] = (
            f"La primera fecha en la tabla es HOY ({primera.strftime(fmt)}). "
            "No debería haber datos del día actual todavía."
        )
        return resultado

    fecha_esperada_principal = fechas_esperadas[0]
    if primera < fecha_esperada_principal:
        resultado["estado"] = "INCORRECTO"
        resultado["detalle"] = (
            f"La fecha más reciente en la tabla es {primera.strftime(fmt)}, "
            f"pero se esperaba {fecha_esperada_principal.strftime(fmt)}. "
            f"Faltan {(fecha_esperada_principal - primera).days} día(s) de cierre."
        )
        resultado["fechas_faltantes"] = fechas_esperadas
        return resultado

    fechas_set = set(fechas_tabla)
    faltantes = [f for f in fechas_esperadas if f not in fechas_set]
    encontradas = [f for f in fechas_esperadas if f in fechas_set]

    resultado["fechas_ok"] = encontradas
    resultado["fechas_faltantes"] = faltantes

    if faltantes:
        resultado["estado"] = "INCORRECTO"
        faltantes_str = ", ".join(f.strftime(fmt) for f in faltantes)
        resultado["detalle"] = (
            f"Faltan las siguientes fechas en la tabla: {faltantes_str}. "
            "Indica que no se realizó cierre para esos días."
        )
    else:
        ok_str = ", ".join(f.strftime(fmt) for f in encontradas)
        resultado["detalle"] = f"Todas las fechas esperadas están presentes: {ok_str}."

    return resultado


# ─────────────────────────────────────────────
# REPORTE TXT (sin cambios respecto al original)
# ─────────────────────────────────────────────
def escribir_reporte(resultados: list, fechas_esperadas: list):
    hoy = datetime.date.today()
    sep  = "=" * 65
    sep2 = "-" * 65
    dias = {0:"Lunes",1:"Martes",2:"Miércoles",3:"Jueves",4:"Viernes"}
    dia_nombre = dias.get(hoy.weekday(), "")

    lineas = [
        sep,
        f"  VERIFICACIÓN DE CIERRES — {dia_nombre} {hoy.strftime('%d/%m/%Y')}",
        f"  Ejecutado: {datetime.datetime.now().strftime('%d/%m/%Y %H:%M:%S')}",
        f"  Fechas esperadas: {', '.join(f.strftime('%d/%m/%Y') for f in fechas_esperadas)}",
        sep, "",
    ]

    for r in resultados:
        icono = {"CORRECTO": "✅", "INCORRECTO": "❌", "ERROR": "⚠️"}.get(r["estado"], "❓")
        es_marc = r["hoja"] == "Marcaciones"
        fmt = "%Y%m%d" if es_marc else "%d/%m/%Y"

        lineas += [
            f"  HOJA: {r['hoja']}",
            f"  ESTADO: {icono} {r['estado']}",
        ]
        if r.get("primera_fecha"):
            lineas.append(f"  Fecha más reciente en tabla: {r['primera_fecha'].strftime(fmt)}")
        lineas.append(f"  Detalle: {r['detalle']}")
        if r.get("fechas_ok"):
            lineas.append(f"  Fechas OK: {', '.join(f.strftime(fmt) for f in r['fechas_ok'])}")
        if r.get("fechas_faltantes"):
            lineas.append(f"  Fechas faltantes: {', '.join(f.strftime(fmt) for f in r['fechas_faltantes'])}")
        lineas += ["", sep2, ""]

    incorrectas = [r["hoja"] for r in resultados if r["estado"] != "CORRECTO"]
    if not incorrectas:
        global_txt = "✅ TODOS LOS CIERRES ESTÁN CORRECTOS"
    else:
        global_txt = f"❌ PROBLEMAS EN: {', '.join(incorrectas)}"

    lineas += [sep, f"  RESUMEN: {global_txt}", sep, ""]

    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write("\n".join(lineas) + "\n")

    log.info(f"\nLog guardado: {LOG_FILE}")
    log.info(f"RESUMEN: {global_txt}")


# ─────────────────────────────────────────────
# EXPORTAR JSON (para registro interno)
# ─────────────────────────────────────────────
def exportar_resultado_json(resultados: list, fechas_esperadas: list):
    """
    Genera resultado_cierres.json con el resumen de la verificación.
    Este archivo queda disponible para consulta o para adjuntar al correo.
    """
    hoy = datetime.date.today()
    todos_correctos = all(r["estado"] == "CORRECTO" for r in resultados)

    hojas_json = []
    for r in resultados:
        es_marc = r["hoja"] == "Marcaciones"
        fmt_src = "%Y%m%d" if es_marc else "%d/%m/%Y"

        faltantes_str = []
        for f in r.get("fechas_faltantes", []):
            if isinstance(f, datetime.date):
                faltantes_str.append(f.strftime("%d/%m/%Y"))
            else:
                try:
                    d = datetime.datetime.strptime(str(f), fmt_src).date()
                    faltantes_str.append(d.strftime("%d/%m/%Y"))
                except Exception:
                    faltantes_str.append(str(f))

        hojas_json.append({
            "hoja": r["hoja"],
            "estado": r["estado"],
            "detalle": r["detalle"],
            "fechas_faltantes": faltantes_str,
        })

    payload = {
        "todos_correctos": todos_correctos,
        "fecha_verificacion": hoy.strftime("%d/%m/%Y"),
        "fechas_esperadas": [f.strftime("%d/%m/%Y") for f in fechas_esperadas],
        "hojas": hojas_json,
    }

    with open(RUTA_RESULTADO_JSON, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)

    log.info(f"JSON exportado: {RUTA_RESULTADO_JSON}")
    return payload


# ─────────────────────────────────────────────
# ENVIAR CORREO VÍA OUTLOOK DESKTOP
# ─────────────────────────────────────────────
def enviar_correo_outlook(payload: dict):
    """
    Envía el resumen de la verificación por correo usando Outlook Desktop (win32com).
    Se llama solo cuando el usuario confirma el envío desde el dashboard.
    """
    try:
        import win32com.client as win32
        import pythoncom
    except ImportError:
        log.error("pywin32 no está instalado. Ejecuta: pip install pywin32")
        return False

    hoy = datetime.date.today().strftime("%d/%m/%Y")
    asunto = ASUNTO_TEMPLATE.format(fecha=hoy)

    todos_ok = payload.get("todos_correctos", False)
    icono_global = "✅" if todos_ok else "❌"

    # Construir tabla HTML con los resultados por hoja
    filas_html = ""
    for h in payload.get("hojas", []):
        icono = {"CORRECTO": "✅", "INCORRECTO": "❌", "ERROR": "⚠️"}.get(h["estado"], "❓")
        faltantes = ", ".join(h.get("fechas_faltantes", [])) or "—"
        filas_html += f"""
        <tr>
          <td style="padding:6px 12px;border-bottom:1px solid #333">{h['hoja']}</td>
          <td style="padding:6px 12px;border-bottom:1px solid #333">{icono} {h['estado']}</td>
          <td style="padding:6px 12px;border-bottom:1px solid #333">{h['detalle']}</td>
          <td style="padding:6px 12px;border-bottom:1px solid #333">{faltantes}</td>
        </tr>"""

    cuerpo_html = f"""
    <html><body style="font-family:Calibri,sans-serif;color:#333;background:#f9f9f9;padding:20px">
    <div style="max-width:700px;margin:0 auto;background:white;border-radius:8px;padding:24px;border:1px solid #ddd">
      <h2 style="margin:0 0 4px">{icono_global} Verificación de Cierres</h2>
      <p style="color:#888;margin:0 0 20px;font-size:13px">
        Fechas verificadas: {', '.join(payload.get('fechas_esperadas', []))}
      </p>
      <table style="width:100%;border-collapse:collapse;font-size:13px">
        <thead>
          <tr style="background:#f0f0f0">
            <th style="padding:8px 12px;text-align:left;border-bottom:2px solid #ddd">Hoja</th>
            <th style="padding:8px 12px;text-align:left;border-bottom:2px solid #ddd">Estado</th>
            <th style="padding:8px 12px;text-align:left;border-bottom:2px solid #ddd">Detalle</th>
            <th style="padding:8px 12px;text-align:left;border-bottom:2px solid #ddd">Fechas faltantes</th>
          </tr>
        </thead>
        <tbody>{filas_html}</tbody>
      </table>
      <p style="margin-top:20px;font-size:12px;color:#aaa">
        Generado automáticamente el {datetime.datetime.now().strftime('%d/%m/%Y %H:%M')}
      </p>
    </div>
    </body></html>
    """

    try:
        pythoncom.CoInitialize()
        outlook = win32.Dispatch("Outlook.Application")
        mail = outlook.CreateItem(0)  # olMailItem

        mail.To = "; ".join(DESTINATARIOS)
        mail.Subject = asunto
        mail.HTMLBody = cuerpo_html

        # Sin adjuntos — solo la tabla HTML en el cuerpo del correo

        # Seleccionar la cuenta de envío
        try:
            for account in outlook.Session.Accounts:
                if REMITENTE.lower() in account.SmtpAddress.lower():
                    mail.SendUsingAccount = account
                    log.info(f"  Enviando desde: {account.SmtpAddress}")
                    break
        except Exception:
            log.info("  Usando cuenta predeterminada de Outlook.")

        mail.Send()
        log.info(f"✅ Correo enviado a: {'; '.join(DESTINATARIOS)}")
        return True

    except Exception as e:
        log.error(f"❌ Error al enviar correo: {e}")
        log.error("  Verifica que Outlook esté abierto y la cuenta esté activa.")
        return False
    finally:
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


# ─────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────
def main():
    # ── Flujo: verificar cierres y enviar correo automáticamente ──────────
    log.info("=" * 60)
    log.info("INICIANDO VERIFICACIÓN DE CIERRES")
    log.info("=" * 60)

    if not os.path.exists(RUTA_EXCEL):
        log.error(f"Archivo no encontrado:\n  {RUTA_EXCEL}")
        sys.exit(1)

    fechas_esperadas = obtener_fechas_esperadas()
    log.info(f"Día: {datetime.date.today().strftime('%A %d/%m/%Y')}")
    log.info(f"Fechas a verificar: {', '.join(f.strftime('%d/%m/%Y') for f in fechas_esperadas)}")

    excel = wb = None
    resultados = []

    try:
        excel, wb = abrir_excel_oculto(RUTA_EXCEL)
        ok_refresh = refresh_y_esperar(excel, wb)
        if not ok_refresh:
            log.warning("El refresh puede no haber completado — revisando datos de todas formas.")

        # ── Verificar RR ──
        log.info("\n[1/3] Verificando hoja: RR")
        ws_rr = wb.Sheets("RR")
        res_rr = verificar_hoja(ws_rr, "RR", "FECHA_COMPLETADO", fechas_esperadas)
        resultados.append(res_rr)
        log.info(f"  → {res_rr['estado']}: {res_rr['detalle']}")

        # ── Verificar WFM ──
        log.info("\n[2/3] Verificando hoja: WFM")
        ws_wfm = wb.Sheets("WFM")
        res_wfm = verificar_hoja(ws_wfm, "WFM", "Fecha", fechas_esperadas)
        resultados.append(res_wfm)
        log.info(f"  → {res_wfm['estado']}: {res_wfm['detalle']}")

        # ── Verificar Marcaciones ──
        log.info("\n[3/3] Verificando hoja: Marcaciones")
        ws_marc = wb.Sheets("Marcaciones")
        res_marc = verificar_hoja(ws_marc, "Marcaciones", "TLDATE", fechas_esperadas,
                                  es_marcaciones=True)
        resultados.append(res_marc)
        log.info(f"  → {res_marc['estado']}: {res_marc['detalle']}")

        wb.Save()
        log.info("\nArchivo guardado.")

    except Exception as e:
        log.error(f"Error inesperado: {e}", exc_info=True)
        resultados.append({
            "hoja": "GENERAL", "estado": "ERROR",
            "detalle": str(e), "primera_fecha": None,
            "fechas_ok": [], "fechas_faltantes": [],
        })
    finally:
        try:
            if wb:    wb.Close(SaveChanges=True)
            if excel: excel.Quit()
            pythoncom.CoUninitialize()
            log.info("Excel cerrado correctamente.")
        except Exception as e:
            log.warning(f"Advertencia al cerrar Excel: {e}")

    # ── Reporte TXT ──
    escribir_reporte(resultados, fechas_esperadas)

    # ── Construir payload ──
    payload = exportar_resultado_json(resultados, fechas_esperadas)

    # ── Reportar resultados al backend para mostrarlos en el panel ──
    job_id = os.environ.get("JOB_ID")
    backend_url = os.environ.get("BACKEND_URL", "https://pagepadre-akhc.onrender.com")
    if job_id:
        try:
            import urllib.request, json as _json
            req_data = _json.dumps(payload).encode("utf-8")
            req = urllib.request.Request(
                f"{backend_url}/agente/jobs/{job_id}/resultado",
                data=req_data,
                headers={"Content-Type": "application/json"},
                method="POST"
            )
            urllib.request.urlopen(req, timeout=5)
            log.info("Resultados enviados al panel.")
        except Exception as e:
            log.warning("No se pudo enviar resultados al panel: %s", e)

    todos_ok = all(r["estado"] == "CORRECTO" for r in resultados)
    if todos_ok:
        log.info("\n✅ TODOS LOS CIERRES ESTÁN CORRECTOS")
    else:
        incorrectas = [r["hoja"] for r in resultados if r["estado"] != "CORRECTO"]
        log.info(f"\n⚠ PROBLEMAS EN: {', '.join(incorrectas)}")

    log.info("\nEnviando correo de notificación...")
    exito = enviar_correo_outlook(payload)
    if exito:
        log.info("✅ Correo enviado correctamente.")
    else:
        log.error("❌ No se pudo enviar el correo.")

    log.info("\n✅ Proceso finalizado.")


if __name__ == "__main__":
    main()