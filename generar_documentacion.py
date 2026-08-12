"""
generar_documentacion.py
Genera los PDFs de documentacion en la carpeta 'documentacion andres'.
Ejecutar: python generar_documentacion.py
"""

import os
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm
from reportlab.lib.colors import HexColor, black, white
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
    HRFlowable, PageBreak, KeepTogether
)
from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_JUSTIFY

OUTPUT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "documentacion andres")
os.makedirs(OUTPUT_DIR, exist_ok=True)

# ── Paleta de colores ──────────────────────────────────────────────────────
ROJO    = HexColor("#C0392B")
ROJO_L  = HexColor("#FADBD8")
GRIS_O  = HexColor("#2C3E50")
GRIS_L  = HexColor("#ECF0F1")
NARANJA = HexColor("#E67E22")
VERDE   = HexColor("#1E8449")
AZUL    = HexColor("#1A5276")

# ── Estilos base ───────────────────────────────────────────────────────────
def get_styles():
    base = getSampleStyleSheet()
    s = {}
    s["titulo"] = ParagraphStyle("titulo", fontName="Helvetica-Bold", fontSize=22,
                                  textColor=white, alignment=TA_CENTER, spaceAfter=6)
    s["subtitulo"] = ParagraphStyle("subtitulo", fontName="Helvetica", fontSize=11,
                                     textColor=white, alignment=TA_CENTER, spaceAfter=4)
    s["h1"] = ParagraphStyle("h1", fontName="Helvetica-Bold", fontSize=14,
                               textColor=white, spaceBefore=14, spaceAfter=4)
    s["h2"] = ParagraphStyle("h2", fontName="Helvetica-Bold", fontSize=11,
                               textColor=GRIS_O, spaceBefore=10, spaceAfter=4)
    s["body"] = ParagraphStyle("body", fontName="Helvetica", fontSize=9,
                                 textColor=black, spaceBefore=2, spaceAfter=3,
                                 leading=14, alignment=TA_JUSTIFY)
    s["bullet"] = ParagraphStyle("bullet", fontName="Helvetica", fontSize=9,
                                   textColor=black, spaceBefore=1, spaceAfter=2,
                                   leftIndent=14, leading=13)
    s["code"] = ParagraphStyle("code", fontName="Courier", fontSize=8,
                                 textColor=AZUL, spaceBefore=2, spaceAfter=2,
                                 leftIndent=14, leading=12)
    s["error_titulo"] = ParagraphStyle("error_titulo", fontName="Helvetica-Bold", fontSize=9,
                                        textColor=ROJO, spaceBefore=4, spaceAfter=1)
    s["nota"] = ParagraphStyle("nota", fontName="Helvetica-Oblique", fontSize=8,
                                 textColor=HexColor("#7F8C8D"), spaceBefore=2, spaceAfter=2,
                                 leading=12)
    return s

def banner(titulo_doc, subtitulo_doc, color=ROJO):
    """Cabecera de portada con color de fondo."""
    data = [[Paragraph(titulo_doc, get_styles()["titulo"])],
            [Paragraph(subtitulo_doc, get_styles()["subtitulo"])]]
    t = Table(data, colWidths=[17*cm])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,-1), color),
        ("TOPPADDING",   (0,0), (-1,-1), 18),
        ("BOTTOMPADDING",(0,0), (-1,-1), 18),
        ("LEFTPADDING",  (0,0), (-1,-1), 12),
        ("RIGHTPADDING", (0,0), (-1,-1), 12),
        ("ROWBACKGROUNDS",(0,0),(-1,-1),[color]),
    ]))
    return t

def seccion(titulo, color=GRIS_O):
    """Bloque de título de sección con fondo."""
    data = [[Paragraph(titulo, get_styles()["h1"])]]
    t = Table(data, colWidths=[17*cm])
    t.setStyle(TableStyle([
        ("BACKGROUND",(0,0),(-1,-1),color),
        ("TOPPADDING",(0,0),(-1,-1),7),
        ("BOTTOMPADDING",(0,0),(-1,-1),7),
        ("LEFTPADDING",(0,0),(-1,-1),10),
    ]))
    return t

def tabla_errores(filas):
    """Tabla de errores conocidos y soluciones."""
    header = [Paragraph("<b>Error / Síntoma</b>", get_styles()["h2"]),
              Paragraph("<b>Causa probable</b>", get_styles()["h2"]),
              Paragraph("<b>Solución</b>", get_styles()["h2"])]
    data = [header]
    s = get_styles()
    for f in filas:
        data.append([Paragraph(f[0], s["body"]),
                     Paragraph(f[1], s["body"]),
                     Paragraph(f[2], s["body"])])
    t = Table(data, colWidths=[5*cm, 5.5*cm, 6.5*cm])
    t.setStyle(TableStyle([
        ("BACKGROUND",  (0,0),(-1,0), ROJO),
        ("TEXTCOLOR",   (0,0),(-1,0), white),
        ("FONTNAME",    (0,0),(-1,0), "Helvetica-Bold"),
        ("FONTSIZE",    (0,0),(-1,-1), 8),
        ("ROWBACKGROUNDS",(0,1),(-1,-1),[GRIS_L, white]),
        ("GRID",        (0,0),(-1,-1), 0.5, HexColor("#BDC3C7")),
        ("VALIGN",      (0,0),(-1,-1), "TOP"),
        ("TOPPADDING",  (0,0),(-1,-1), 5),
        ("BOTTOMPADDING",(0,0),(-1,-1),5),
        ("LEFTPADDING", (0,0),(-1,-1), 6),
    ]))
    return t

def tabla_info(filas):
    """Tabla de 2 columnas: campo / valor."""
    s = get_styles()
    data = []
    for f in filas:
        data.append([Paragraph(f"<b>{f[0]}</b>", s["body"]),
                     Paragraph(f[1], s["body"])])
    t = Table(data, colWidths=[5*cm, 12*cm])
    t.setStyle(TableStyle([
        ("ROWBACKGROUNDS",(0,0),(-1,-1),[GRIS_L, white]),
        ("GRID",        (0,0),(-1,-1), 0.3, HexColor("#D5D8DC")),
        ("VALIGN",      (0,0),(-1,-1), "TOP"),
        ("TOPPADDING",  (0,0),(-1,-1), 4),
        ("BOTTOMPADDING",(0,0),(-1,-1),4),
        ("LEFTPADDING", (0,0),(-1,-1), 6),
    ]))
    return t

def bp(txt):
    return Paragraph(f"• {txt}", get_styles()["bullet"])

def p(txt):
    return Paragraph(txt, get_styles()["body"])

def h2(txt):
    return Paragraph(txt, get_styles()["h2"])

def code(txt):
    return Paragraph(txt, get_styles()["code"])

def sp(n=8):
    return Spacer(1, n)

def hr():
    return HRFlowable(width="100%", thickness=0.5, color=HexColor("#D5D8DC"), spaceAfter=6)

def make_pdf(filename, story):
    path = os.path.join(OUTPUT_DIR, filename)
    doc = SimpleDocTemplate(path, pagesize=A4,
                            leftMargin=2*cm, rightMargin=2*cm,
                            topMargin=2*cm, bottomMargin=2*cm)
    doc.build(story)
    print(f"  Generado: {filename}")
    return path

# ═══════════════════════════════════════════════════════════════════════════
# 1. PANEL WEB (Página Padre)
# ═══════════════════════════════════════════════════════════════════════════
def doc_panel():
    story = []
    story += [banner("PANEL DE AUTOMATIZACIONES", "Documentación técnica · Página Padre", AZUL), sp(16)]

    story += [seccion("1. Descripción general"), sp(6)]
    story += [p("El Panel de Automatizaciones es un sistema web que permite ejecutar, monitorear "
                "y gestionar scripts de Python remotamente desde cualquier navegador, sin necesidad "
                "de acceso directo al PC de trabajo."), sp(4)]
    story += [p("La arquitectura se compone de cuatro piezas:"), sp(4)]
    story += [tabla_info([
        ["Frontend",  "Página HTML alojada en Netlify (candid-mochi-ccd7c4.netlify.app). Muestra la lista de scripts, botones de ejecución, logs en tiempo real y controles de envío de correo."],
        ["Backend",   "API REST con FastAPI alojada en Render (pagepadre-akhc.onrender.com). Recibe órdenes del frontend, las persiste en MongoDB y las entrega al agente."],
        ["MongoDB Atlas", "Base de datos en la nube. Guarda el catálogo de scripts, el historial de ejecuciones (máx. 2 por script) y los logs de cada ejecución."],
        ["Agente local", "Proceso Python que corre en el PC de trabajo (agente.py). Consulta el backend cada 8 s, ejecuta los scripts y reporta resultados en tiempo real."],
    ]), sp(10)]

    story += [seccion("2. Cómo iniciar el sistema"), sp(6)]
    story += [h2("Arrancar el agente (PC de trabajo)"), sp(4)]
    story += [code('cd "D:\\...\\paginaDiana\\PaginaPADRE\\backend"'), sp(2)]
    story += [code('python agente.py'), sp(6)]
    story += [p("El agente debe estar corriendo para que los botones del panel funcionen. "
                "Si el agente está activo, el indicador verde aparece en la esquina inferior izquierda del panel."), sp(6)]

    story += [h2("Acceder al panel"), sp(4)]
    story += [bp("URL: https://candid-mochi-ccd7c4.netlify.app"), sp(2)]
    story += [bp("No requiere login. Cualquier persona con el enlace puede acceder."), sp(6)]

    story += [seccion("3. Flujo de una ejecución"), sp(6)]
    story += [p("1. El usuario selecciona un script en la barra lateral izquierda y presiona Ejecutar."), sp(2)]
    story += [p("2. El frontend envía POST /jobs al backend, que crea un job en estado 'pendiente'."), sp(2)]
    story += [p("3. El agente detecta el job pendiente, verifica dependencias y ejecuta el comando."), sp(2)]
    story += [p("4. Los logs del script se envían al backend línea a línea y aparecen en la terminal del panel."), sp(2)]
    story += [p("5. Al finalizar, si el script requiere confirmación de correo, el panel muestra los botones "
                "'Sí, enviar correo' / 'No, reejecutar'. Si el usuario confirma, el agente ejecuta el comando de envío."), sp(2)]
    story += [p("6. El job pasa a estado 'finalizado'. Se mantienen las últimas 2 ejecuciones por script."), sp(10)]

    story += [seccion("4. Dependencias entre scripts"), sp(6)]
    story += [p("Brownfield requiere que Verificar Cierres haya finalizado exitosamente el mismo día "
                "Y que todos sus resultados estén correctos (ninguna hoja con fechas faltantes). "
                "Si Cierres terminó con problemas, Brownfield no puede ejecutarse."), sp(6)]

    story += [seccion("5. Archivos importantes"), sp(6)]
    story += [tabla_info([
        ["agente.py",           "Proceso local. Debe estar corriendo siempre."],
        ["main.py",             "API del backend desplegada en Render."],
        ["database.py",         "Conexión a MongoDB Atlas."],
        [".env",                "Contiene MONGODB_URI. No compartir."],
        ["cargar_scripts.py",   "Actualiza el catálogo de scripts en MongoDB. Ejecutar tras cada cambio."],
        ["index.html",          "Interfaz web desplegada en Netlify."],
        ["session_webmail.json","Sesión guardada del webmail Outlook. Compartida por todos los scripts de correo."],
    ]), sp(10)]

    story += [seccion("6. Errores frecuentes y soluciones"), sp(6)]
    story += [tabla_errores([
        ["El panel muestra 'Sin conexión'",
         "El backend en Render está dormido (plan gratuito duerme tras 15 min de inactividad)",
         "Esperar 30-60 s y recargar. La primera petición despierta el servicio."],
        ["El botón Ejecutar no responde / job queda en 'pendiente'",
         "El agente no está corriendo",
         "Ejecutar 'python agente.py' en el PC de trabajo."],
        ["Los logs no aparecen en tiempo real",
         "El script no hace flush en sus prints",
         "El agente envía PYTHONUNBUFFERED=1 a los subprocesos. Si el problema persiste, verificar que el script use builtins.print con flush=True."],
        ["Error al eliminar job: 400",
         "Se intentó borrar un job activo",
         "Cancelar primero el job desde el panel y luego eliminarlo."],
        ["Sesión del webmail expirada",
         "La sesión de Outlook web tiene tiempo de vida limitado",
         "Ejecutar 'python guardar_sesion_webmail.py' en la carpeta aut-afectacion."],
        ["MongoDB no conecta",
         "MONGODB_URI incorrecta o cluster detenido",
         "Verificar el archivo .env y que el cluster en MongoDB Atlas esté activo."],
    ]), sp(4)]
    make_pdf("01_Panel_Web.pdf", story)

doc_panel()


# ═══════════════════════════════════════════════════════════════════════════
# 2. VERIFICAR CIERRES
# ═══════════════════════════════════════════════════════════════════════════
def doc_cierres():
    story = []
    story += [banner("VERIFICAR CIERRES", "Automatización · CierresAuto\\verificar_cierres.py", ROJO), sp(16)]

    story += [seccion("1. Descripción"), sp(6)]
    story += [p("Verifica que las hojas RR, WFM y Marcaciones del Excel de cierres tengan las fechas "
                "esperadas actualizadas. Si el día es lunes verifica viernes+sábado+domingo; "
                "cualquier otro día verifica solo el día anterior. "
                "Al finalizar reporta los resultados al panel web y envía un correo con la tabla de resultados."), sp(10)]

    story += [seccion("2. Archivo fuente"), sp(6)]
    story += [tabla_info([
        ["Ruta", r"D:\...\CierresAuto\verificar_cierres.py"],
        ["Dependencias Python", "pywin32, pythoncom (win32com)"],
        ["Archivo Excel", r"D:\...\Escritorio\cierres X tipo de trabajo.xlsx"],
        ["Destinatario correo", "diana.aristizabalg@claro.com.co"],
        ["Envío de correo", "Automático al terminar (sin confirmación del usuario)"],
        ["Dependencias de scripts", "Ninguna"],
    ]), sp(10)]

    story += [seccion("3. Flujo paso a paso"), sp(6)]
    for i, paso in enumerate([
        "Abre el Excel en segundo plano (invisible) usando win32com.",
        "Ejecuta Refresh All y espera hasta 6 minutos a que terminen las conexiones.",
        "Verifica la hoja RR: busca la columna FECHA_COMPLETADO y comprueba que las fechas esperadas estén presentes.",
        "Verifica la hoja WFM: busca la columna Fecha.",
        "Verifica la hoja Marcaciones: busca la columna TLDATE (formato YYYYMMDD).",
        "Guarda el Excel y lo cierra.",
        "Exporta resultado_cierres.json con el resumen.",
        "Reporta los resultados al backend (panel web) via POST /agente/jobs/{id}/resultado.",
        "Envía correo por Outlook Desktop (win32com) con tabla HTML. Sin adjuntos.",
    ], 1):
        story += [bp(f"Paso {i}: {paso}")]
    story += [sp(10)]

    story += [seccion("4. Lógica de validación"), sp(6)]
    story += [p("Para cada hoja se verifica:"), sp(4)]
    story += [bp("Que la columna de fechas exista y no esté vacía.")]
    story += [bp("Que la fecha más reciente en la tabla NO sea el día de hoy (los datos de hoy no deben existir todavía).")]
    story += [bp("Que la fecha más reciente sea igual o mayor a la fecha esperada.")]
    story += [bp("Que todas las fechas esperadas estén presentes en la tabla."), sp(6)]
    story += [p("Si alguna verificación falla, el estado de esa hoja es INCORRECTO o ERROR, "
                "y el job de Brownfield queda bloqueado para ese día."), sp(10)]

    story += [seccion("5. Importancia para Brownfield"), sp(6)]
    story += [p("El agente verifica el campo datos_resultado.todos_correctos del job de Verificar Cierres "
                "antes de permitir que Brownfield se ejecute. Si es False, Brownfield se bloquea "
                "y muestra el error en el panel."), sp(10)]

    story += [seccion("6. Errores frecuentes y soluciones"), sp(6)]
    story += [tabla_errores([
        ["'Archivo no encontrado: cierres X tipo de trabajo.xlsx'",
         "El Excel no está en la ruta configurada",
         "Verificar que el archivo existe en D:\\...\\Escritorio\\cierres X tipo de trabajo.xlsx"],
        ["'Refresh no terminó en 360s'",
         "La conexión de datos del Excel tarda más de 6 min o falló",
         "Abrir el Excel manualmente, actualizar y volver a ejecutar."],
        ["'No se encontró la columna FECHA_COMPLETADO'",
         "El nombre de la columna cambió en el Excel",
         "Revisar el Excel y actualizar la variable nombre_col en el script."],
        ["Correo no sale / error win32com",
         "Outlook no está instalado o la cuenta no está configurada",
         "Verificar que Outlook Desktop está instalado y con sesión activa. Ejecutar el script directamente para ver el error."],
        ["Resultados no aparecen en el panel",
         "La variable de entorno JOB_ID no fue pasada por el agente",
         "Asegurarse de usar la versión actualizada de agente.py que pasa JOB_ID como env variable."],
    ])]
    make_pdf("02_Verificar_Cierres.pdf", story)

doc_cierres()


# ═══════════════════════════════════════════════════════════════════════════
# 3. BROWNFIELD
# ═══════════════════════════════════════════════════════════════════════════
def doc_brownfield():
    story = []
    story += [banner("BROWNFIELD", "Automatización · autBrown\\Brown.py", HexColor("#6C3483")), sp(16)]

    story += [seccion("1. Descripción"), sp(6)]
    story += [p("Refresca el Excel INFORME BROWNFIELD con datos actualizados, luego abre Power BI Desktop, "
                "actualiza el reporte BROWNFIELD.pbix, captura el canvas y envía el resultado por correo. "
                "Usa un sistema de sesión (JSON) para retomar la ejecución si se interrumpe. "
                "Requiere que Verificar Cierres haya finalizado exitosamente el mismo día."), sp(10)]

    story += [seccion("2. Archivo fuente"), sp(6)]
    story += [tabla_info([
        ["Ruta", r"D:\...\autBrown\Brown.py"],
        ["Dependencias Python", "pyautogui, pygetwindow, Pillow, pywin32, psutil"],
        ["Excel fuente", r"D:\...\diana informes de vacaciones\INFORME BROWNFIELD.xlsx"],
        ["Archivo Power BI", r"D:\...\diana informes de vacaciones\BROWNFIELD.pbix"],
        ["Dependencia de script", "Verificar Cierres (debe completarse con todos_correctos=True)"],
        ["Envío de correo", "Con confirmación del usuario en el panel"],
        ["Sesión de reinicio", r"autBrown\sesion_brownfield.json"],
    ]), sp(10)]

    story += [seccion("3. Flujo paso a paso"), sp(6)]
    for i, paso in enumerate([
        "Carga la sesión previa (sesion_brownfield.json) para retomar si hubo interrupción.",
        "Abre INFORME BROWNFIELD.xlsx y espera hasta 6 minutos a que cargue.",
        "Refresca la conexión 'Consulta1' (Power Query). Intenta 3 métodos: Connections, ListObject/QueryTable, y UI con pyautogui.",
        "Guarda y cierra el Excel (espera 2 min para que el guardado termine).",
        "Abre BROWNFIELD.pbix con Power BI Desktop.",
        "Hace clic en el botón Actualizar del ribbon (coordenadas fijas: X=537, Y=91).",
        "Espera 6 minutos a que Power BI actualice los datos.",
        "Captura el canvas (usa canvas_coords.json si existe, si no captura la ventana completa).",
        "Guarda la captura como PNG en la carpeta temporal.",
        "El usuario confirma el envío en el panel web.",
        "El agente ejecuta el envío del correo.",
        "Limpia la imagen temporal y elimina la sesión.",
    ], 1):
        story += [bp(f"Paso {i}: {paso}")]
    story += [sp(10)]

    story += [seccion("4. Sistema de sesión"), sp(6)]
    story += [p("Si el script se interrumpe en cualquier paso, el archivo sesion_brownfield.json guarda "
                "qué pasos ya completó. Al ejecutar de nuevo, retoma desde donde se quedó sin repetir "
                "los pasos anteriores. La sesión se elimina solo al completar el flujo completo."), sp(10)]

    story += [seccion("5. Calibración del canvas de Power BI"), sp(6)]
    story += [p("Si la captura incluye barras o elementos del ribbon, ejecutar el script de calibración:"), sp(4)]
    story += [code(r"python calibrar_canvas.py  (ubicado en autBrown\)"), sp(4)]
    story += [p("Este script guarda las coordenadas en canvas_coords.json y Brown.py las usará automáticamente."), sp(10)]

    story += [seccion("6. Errores frecuentes y soluciones"), sp(6)]
    story += [tabla_errores([
        ["'Archivo no encontrado: INFORME BROWNFIELD.xlsx'",
         "El Excel no está en la ruta configurada",
         r"Verificar que existe en D:\...\diana informes de vacaciones\INFORME BROWNFIELD.xlsx"],
        ["'No se encontró la ventana de Excel'",
         "El Excel tardó más de 6 min en abrir o tiene un nombre diferente",
         "Reducir ESPERA_ABRIR_EXCEL o ajustar el fragmento de ventana en la config."],
        ["Refresco de datos falla con los 3 métodos",
         "La conexión Power Query cambió de nombre o estructura",
         "Abrir el Excel, revisar el nombre exacto de la conexión y actualizar NOMBRE_TABLA_DATA."],
        ["Power BI no actualiza (clic no funciona)",
         "Las coordenadas del botón Actualizar cambiaron por cambio de resolución",
         "Actualizar PBI_BTN_ACTUALIZAR_X y PBI_BTN_ACTUALIZAR_Y en el script."],
        ["'Dependencias no cumplidas: Verificar Cierres'",
         "Verificar Cierres no se ejecutó hoy o tuvo errores",
         "Ejecutar Verificar Cierres primero y asegurarse que todos los resultados sean CORRECTO."],
        ["Sesión corrupta / script empieza desde paso incorrecto",
         "El JSON de sesión quedó en estado inconsistente",
         r"Eliminar manualmente autBrown\sesion_brownfield.json y ejecutar de nuevo."],
    ])]
    make_pdf("03_Brownfield.pdf", story)

doc_brownfield()


# ═══════════════════════════════════════════════════════════════════════════
# 4. POWER AUT (AFECTACIÓN Y DESEMPEÑO)
# ═══════════════════════════════════════════════════════════════════════════
def doc_poweraut():
    story = []
    story += [banner("POWER AUT — AFECTACIÓN Y DESEMPEÑO",
                     "Automatización · aut-afectacion\\poweraut.py", HexColor("#1A5276")), sp(16)]

    story += [seccion("1. Descripción"), sp(6)]
    story += [p("Extrae los valores de BackLog de afectación y desempeño desde un reporte de Power BI "
                "en línea, para los aliados CONECTAR y CICSA (Tabasco). Escribe los datos en las hojas "
                "Conectar y Tabasco del Excel de seguimiento. Al finalizar espera confirmación del usuario "
                "para enviar el correo con el Excel adjunto."), sp(10)]

    story += [seccion("2. Archivos fuente"), sp(6)]
    story += [tabla_info([
        ["Script principal", r"D:\...\aut-afectacion\poweraut.py"],
        ["Script de envío",  r"D:\...\aut-afectacion\enviar_correo.py"],
        ["Dependencias Python", "playwright, openpyxl"],
        ["Excel destino",    r"D:\...\afectacion y desempeño\Seguimiento_de_Reporting_...xlsx"],
        ["Reporte Power BI", "app.powerbi.com (reportId=642bb3ec-...)"],
        ["Sesión del navegador", r"aut-afectacion\browser_data\ (perfil Chromium persistente)"],
        ["Envío de correo", "Con confirmación del usuario en el panel"],
    ]), sp(10)]

    story += [seccion("3. Lógica de fechas"), sp(6)]
    story += [p("El script siempre procesa el día anterior, nunca hoy:"), sp(4)]
    story += [bp("Lunes: procesa viernes + sábado + domingo (3 fechas).")]
    story += [bp("Cualquier otro día: procesa solo ayer (1 fecha).")]
    story += [bp("Si hubo festivo: ejecutar el script ese mismo día desde el panel; procesará 'ayer' automáticamente.")]
    story += [sp(4)]
    story += [p("Ya NO existe la pregunta interactiva '¿Ayer fue festivo?' — fue eliminada para compatibilidad con el panel."), sp(10)]

    story += [seccion("4. Flujo paso a paso"), sp(6)]
    for i, paso in enumerate([
        "Abre el reporte de Power BI con Playwright (perfil guardado en browser_data/).",
        "Si la sesión expiró, termina con error indicando que se debe ejecutar manualmente una vez para renovar la sesión.",
        "Aplica el filtro Regional: R3 Occidente.",
        "Para cada fecha a procesar, y para cada aliado (CONECTAR y CICSA): aplica los filtros de Afectación (Back Total, E&N, Masivo, Troncales) y Desempeño (Back Total, Degradación, Reclamaciones), extrayendo los valores de las barras del gráfico.",
        "Escribe los valores extraídos en el Excel de seguimiento (celdas de la fila correspondiente a la fecha).",
        "Guarda el Excel.",
        "El script termina. El panel muestra el botón de confirmación de correo.",
        "Al confirmar, el agente ejecuta enviar_correo.py que envía el Excel adjunto por el webmail de Outlook.",
    ], 1):
        story += [bp(f"Paso {i}: {paso}")]
    story += [sp(10)]

    story += [seccion("5. Extracción de valores del gráfico"), sp(6)]
    story += [p("Cada grupo de barras tiene 3 elementos: azul (backlog anterior), naranja (nuevos), gris (cerrados). "
                "El valor 'amarillo' (backlog del día) = azul + naranja - gris. "
                "La extracción usa el atributo aria-posinset para identificar el grupo correcto según el offset del día."), sp(10)]

    story += [seccion("6. Errores frecuentes y soluciones"), sp(6)]
    story += [tabla_errores([
        ["'Sesión expirada — renueva la sesión'",
         "El perfil de Chromium no tiene sesión válida de Power BI",
         r"Ejecutar manualmente python poweraut.py desde la carpeta aut-afectacion, iniciar sesión cuando abra el navegador y presionar ENTER."],
        ["Se encontraron 0 barras en el gráfico",
         "El desplegable de filtros quedó abierto",
         "El script intenta cerrar desplegables con Escape. Si persiste, revisar que los XPATH de los filtros sigan siendo válidos."],
        ["'Fecha YYYY-MM-DD no encontrada en esta tabla'",
         "La fecha no existe como fila en el Excel o la columna de fechas usa un formato diferente",
         "Verificar que el Excel tiene la fila de esa fecha y que el formato coincide (dd/mm/yyyy o número serial de Excel)."],
        ["Hoja no encontrada en el Excel",
         "El nombre de la hoja cambió",
         "Revisar los nombres de hoja en el Excel y actualizar el mapeo en write_to_excel_advanced()."],
        ["Correo no se envía desde el webmail",
         "Sesión del webmail expirada",
         r"Ejecutar python guardar_sesion_webmail.py en aut-afectacion\."],
    ])]
    make_pdf("04_Power_Aut_Afectacion.pdf", story)

doc_poweraut()


# ═══════════════════════════════════════════════════════════════════════════
# 5. BACKLOG MANTENIMIENTO
# ═══════════════════════════════════════════════════════════════════════════
def doc_backlog():
    story = []
    story += [banner("BACKLOG MANTENIMIENTO OCCIDENTE",
                     "Automatización · mantenimientoaut\\backlog.py", NARANJA), sp(16)]

    story += [seccion("1. Descripción"), sp(6)]
    story += [p("Accede al portal interno moduloccot.ngrok.app, navega a la sección Back UMM > Mantenimiento, "
                "captura un screenshot de la tabla y descarga el Excel del reporte. "
                "Antes de continuar, valida que la fecha de última actualización sea del día actual "
                "y que sea más reciente que la ejecución anterior (para evitar enviar datos duplicados). "
                "El envío del correo requiere confirmación del usuario en el panel."), sp(10)]

    story += [seccion("2. Archivos fuente"), sp(6)]
    story += [tabla_info([
        ["Script principal",  r"D:\...\mantenimientoaut\backlog.py"],
        ["Script de envío",   r"D:\...\mantenimientoaut\enviar_backlog.py"],
        ["Sesión del portal", r"mantenimientoaut\session_outlook.json"],
        ["Sesión webmail",    r"aut-afectacion\session_webmail.json (compartida)"],
        ["Screenshots",       r"mantenimientoaut\temp_output\backlog_mto_YYYYMMDD_HHMMSS.png"],
        ["Excel descargado",  r"C:\Users\38518871\Downloads\mantenimiento_*.csv"],
        ["Hora última ejecución", r"mantenimientoaut\ultima_hora_backlog.txt"],
        ["Horarios esperados", "7:00 | 11:00 | 14:00 | 17:00"],
        ["Envío de correo", "Con confirmación del usuario en el panel"],
    ]), sp(10)]

    story += [seccion("3. Validación de hora de actualización"), sp(6)]
    story += [p("El portal muestra el campo 'Última actualización: DD mmm AAAA - HH:MM'. "
                "El script espera hasta 60 segundos a que la fecha cargue (no sea 'Cargando...'). "
                "Luego aplica 3 validaciones:"), sp(4)]
    story += [bp("La fecha debe ser del día actual (no de días anteriores).")]
    story += [bp("La hora debe ser diferente a la hora de la ejecución anterior (guardada en ultima_hora_backlog.txt).")]
    story += [bp("Si pasa ambas validaciones, guarda la hora nueva en ultima_hora_backlog.txt."), sp(6)]
    story += [p("Esto garantiza que cada ejecución usa datos frescos y no se envía el mismo reporte dos veces."), sp(10)]

    story += [seccion("4. Flujo del envío de correo (enviar_backlog.py)"), sp(6)]
    story += [p("El envío se hace como proceso separado para evitar conflictos entre las dos sesiones "
                "de Playwright (la del portal y la del webmail). El flujo es:"), sp(4)]
    for i, paso in enumerate([
        "Abre outlook.office.com con el perfil guardado.",
        "Copia la imagen del screenshot al portapapeles de Windows (win32clipboard).",
        "Abre un nuevo correo, escribe el texto y pega la imagen con Ctrl+V justo debajo del texto (antes de la firma).",
        "Adjunta el Excel descargado (filtrado por nombre mantenimiento_*).",
        "Hace clic en Enviar.",
    ], 1):
        story += [bp(f"Paso {i}: {paso}")]
    story += [sp(10)]

    story += [seccion("5. Errores frecuentes y soluciones"), sp(6)]
    story += [tabla_errores([
        ["'La fecha de actualización no cargo en 60s'",
         "El portal no cargó los datos a tiempo",
         "Verificar que el portal https://moduloccot.ngrok.app esté activo. Si el ngrok cambió de URL, actualizar SITE_URL en backlog.py."],
        ["'La fecha del reporte NO es del dia de hoy'",
         "Los datos del portal no se actualizaron todavía",
         "Esperar a que el sistema actualice los datos y volver a ejecutar."],
        ["'Reporte desactualizado: la hora es igual a la ejecución anterior'",
         "Se ejecutó demasiado seguido sin que el reporte cambiara",
         "Esperar al menos hasta el siguiente horario de actualización (7, 11, 14 o 17 h)."],
        ["Screenshot en blanco o incompleto",
         "La página no terminó de renderizar",
         "Aumentar el time.sleep(3) antes del screenshot en run_web_automation()."],
        ["'No se encontro screenshot en temp_output'",
         "El script principal falló antes de generar el screenshot",
         "Revisar el log automation.log para identificar el error y ejecutar de nuevo."],
        ["Excel adjuntado es el incorrecto",
         "Hay otros Excel en Downloads con nombre diferente a mantenimiento_*",
         "La función buscar_excel_reciente() filtra por 'mantenimiento_*'. Verificar que el nombre del archivo descargado coincida."],
        ["Error al pegar imagen (win32clipboard)",
         "Pillow o pywin32 no instalados",
         "pip install pillow pywin32"],
    ])]
    make_pdf("05_Backlog_Mantenimiento.pdf", story)

doc_backlog()


# ═══════════════════════════════════════════════════════════════════════════
# 6. CLARO BOX
# ═══════════════════════════════════════════════════════════════════════════
def doc_clarobox():
    story = []
    story += [banner("CLARO BOX", "Automatización · ClaroBoxaut\\copia.py", HexColor("#117A65")), sp(16)]

    story += [seccion("1. Descripción"), sp(6)]
    story += [p("Abre el Excel BASE CLARO BOX, refresca la consulta Power Query de la hoja Consulta3, "
                "aplica un filtro de fecha en la tabla dinámica de la hoja 'base', captura la tabla "
                "como imagen y la envía por correo con el Excel adjunto. "
                "El modo (hoy / mañana) se detecta por la hora: antes de las 16:00 filtra hoy, "
                "después de las 16:00 filtra el día siguiente."), sp(10)]

    story += [seccion("2. Archivo fuente"), sp(6)]
    story += [tabla_info([
        ["Ruta", r"D:\...\ClaroBoxaut\copia.py"],
        ["Dependencias Python", "pyautogui, pygetwindow, Pillow, pywin32"],
        ["Excel fuente", r"D:\...\ClaroBoxaut\BASE CLARO BOX (1).xlsx"],
        ["Hoja que se refresca", "Consulta3"],
        ["Hoja con tabla dinámica", "base"],
        ["Nombre tabla dinámica", "TablaDinámica1"],
        ["Campo de filtro", "Fecha"],
        ["Destinatario", "38518871@claro.com.co"],
        ["Envío de correo", "Con confirmación del usuario en el panel"],
    ]), sp(10)]

    story += [seccion("3. Flujo paso a paso"), sp(6)]
    for i, paso in enumerate([
        "Determina el modo (hoy/mañana) según la hora actual o el argumento pasado por línea de comandos.",
        "Abre el Excel con win32com (reutiliza instancia activa si existe).",
        "Navega a la hoja Consulta3 y envía la secuencia de teclas Alt→J→T→F→A para actualizar la query.",
        "Espera hasta 50 segundos a que termine el refresco.",
        "Navega a la hoja 'base', filtra el campo Fecha de la tabla dinámica al día objetivo.",
        "Envía Alt→J→T→F→1→Z para actualizar la tabla dinámica.",
        "Captura el rango de la tabla (A6 hasta la última celda con datos) como imagen BMP.",
        "Guarda y cierra el Excel.",
        "El usuario confirma el envío en el panel.",
        "Envía el correo con la imagen embebida y el Excel adjunto via Outlook Desktop.",
        "Elimina la imagen temporal.",
    ], 1):
        story += [bp(f"Paso {i}: {paso}")]
    story += [sp(10)]

    story += [seccion("4. Horarios de ejecución"), sp(6)]
    story += [tabla_info([
        ["8:00 AM",  "Filtra fecha ACTUAL → envía a destinatarios"],
        ["4:00 PM",  "Filtra fecha de MAÑANA → envía a destinatarios"],
    ]), sp(10)]

    story += [seccion("5. Errores frecuentes y soluciones"), sp(6)]
    story += [tabla_errores([
        ["'No se encontró la ventana de Excel'",
         "El Excel no abrió a tiempo o su título es diferente",
         "Verificar que el archivo se llama exactamente 'BASE CLARO BOX (1).xlsx' y ajustar FRAGMENTO_VENTANA si cambió."],
        ["'No se encontró PivotItem para YYYY-MM-DD'",
         "La fecha objetivo no tiene datos en la tabla dinámica",
         "Verificar que existen registros para esa fecha en Consulta3. Si el filtro es de mañana, puede que no haya datos aún."],
        ["Refresh de Consulta3 no termina",
         "La conexión de datos está caída o el servidor tarda más de 50 s",
         "Aumentar ESPERA_REFRESH_QUERY en la configuración del script."],
        ["La imagen capturada está vacía",
         "El portapapeles no recibió la imagen del rango",
         "El script tiene un fallback de captura de pantalla completa. Si falla, revisar que el rango A6:Xn tenga datos."],
        ["Error de Outlook al enviar",
         "El nuevo Outlook no soporta COM",
         "El script usa win32com que requiere Outlook clásico. Si se usa el nuevo Outlook, migrar el envío a webmail."],
    ])]
    make_pdf("06_Claro_Box.pdf", story)

doc_clarobox()


# ═══════════════════════════════════════════════════════════════════════════
# 7. NODOS
# ═══════════════════════════════════════════════════════════════════════════
def doc_nodos():
    story = []
    story += [banner("NODOS DIAGNOSTICADOR", "Automatización · NodosAut\\copia.py", HexColor("#4A235A")), sp(16)]

    story += [seccion("1. Descripción"), sp(6)]
    story += [p("Lee un Excel con cuentas de abonados que tienen nodos incorrectos, consulta cada cuenta "
                "en el Diagnosticador Residencial interno, extrae el nodo asignado y la dirección del cliente "
                "(usando el botón 'Vecinos'), y guarda los resultados en el mismo Excel. "
                "Al finalizar, espera confirmación del usuario para enviar el Excel por correo."), sp(10)]

    story += [seccion("2. Archivo fuente"), sp(6)]
    story += [tabla_info([
        ["Ruta", r"D:\...\NodosAut\copia.py"],
        ["Dependencias Python", "playwright (async), openpyxl, pywin32 (para envío)"],
        ["Excel fuente/destino", r"D:\...\NodosAut\NodosIncorrectos.xlsx"],
        ["URL del diagnositicador", "http://100.123.246.38/diagnosticador/residencial/"],
        ["Columna de entrada", "CUENTA"],
        ["Columnas de salida", "nodo_diagnosticador, Direccion_diagnosticador"],
        ["Reinicio de sesión", "Cada 5 cuentas procesadas"],
        ["Envío de correo", "Con confirmación del usuario en el panel (--enviar-correo)"],
    ]), sp(10)]

    story += [seccion("3. Flujo paso a paso"), sp(6)]
    for i, paso in enumerate([
        "Carga el Excel y extrae las cuentas que aún no tienen nodo_diagnosticador.",
        "Abre el Diagnosticador Residencial con Playwright (headless=False).",
        "Para cada cuenta: escribe la cuenta en el campo de búsqueda, hace Tab para confirmar, presiona Consultar (2 veces si es necesario).",
        "Espera hasta 50 s a que aparezca el resultado (detecta el elemento 'Nodo:' en el DOM).",
        "Extrae el valor del nodo desde el último elemento 'Nodo:' visible.",
        "Si encontró el nodo, abre el popup 'Vecinos' y extrae la dirección del cliente.",
        "Guarda el nodo y dirección en el Excel inmediatamente (para no perder datos si falla).",
        "Cada 5 cuentas reinicia la sesión del navegador para evitar acumulación de memoria.",
        "Al terminar, imprime [LISTO_PARA_CORREO] y espera confirmación.",
        "Al confirmar, el agente ejecuta el script con --enviar-correo que envía el Excel via Outlook COM.",
    ], 1):
        story += [bp(f"Paso {i}: {paso}")]
    story += [sp(10)]

    story += [seccion("4. Lógica de reanudación"), sp(6)]
    story += [p("El script omite automáticamente las cuentas que ya tienen un valor en nodo_diagnosticador. "
                "Si el proceso se interrumpe, se puede ejecutar de nuevo y continuará desde donde se quedó."), sp(10)]

    story += [seccion("5. Errores frecuentes y soluciones"), sp(6)]
    story += [tabla_errores([
        ["'Columna CUENTA no encontrada'",
         "El Excel no tiene la columna con ese nombre exacto",
         "Verificar que el Excel tiene columnas llamadas exactamente 'CUENTA' y 'nodo_diagnosticador'."],
        ["Login falla después de 3 intentos",
         "El Diagnosticador no responde o las credenciales cambiaron",
         "Verificar USUARIO y CONTRASENA en el script. Verificar que http://100.123.246.38 es accesible desde la red."],
        ["'NO ENCONTRADO' para todas las cuentas",
         "La estructura HTML del Diagnosticador cambió",
         "Revisar los XPATHs y JS selectors en el script. El sistema Vaadin puede cambiar sus clases CSS."],
        ["Popup de Vecinos no cierra",
         "El ID del botón de cerrar cambió",
         "El script tiene 3 fallbacks (ID conocido, selector genérico, Escape). Verificar XP_CERRAR_VECINOS."],
        ["Excel no se guarda / datos perdidos",
         "Error de permisos o Excel abierto en otro proceso",
         "Cerrar el Excel si está abierto manualmente y volver a ejecutar."],
    ])]
    make_pdf("07_Nodos_Diagnosticador.pdf", story)

doc_nodos()


# ═══════════════════════════════════════════════════════════════════════════
# 8. OTs FINAL
# ═══════════════════════════════════════════════════════════════════════════
def doc_ots():
    story = []
    story += [banner("OTs FINAL", "Automatización · OTsFinal\\ots\\copiaOTs.py", HexColor("#1B4F72")), sp(16)]

    story += [seccion("1. Descripción"), sp(6)]
    story += [p("Descarga la base fibra procesada del sistema GIR, la ordena y filtra por regional Occidente, "
                "copia los datos al Excel destino, luego busca cada OT en SharePoint, descarga el documento "
                "Word asociado, cuenta las imágenes del informe y marca las OTs que cumplen con ≥3 imágenes "
                "como 'Entregado' en la hoja 'cruce'. No envía correo."), sp(10)]

    story += [seccion("2. Archivos fuente"), sp(6)]
    story += [tabla_info([
        ["Ruta principal", r"D:\...\OTsFinal\ots\copiaOTs.py"],
        ["Dependencias Python", "selenium, playwright, pandas, openpyxl, python-docx"],
        ["Chromedriver", r"C:\chromedriver-win64\chromedriver.exe"],
        ["URL GIR", "https://reportinggir.claro.com.co/ReportingGIR/loginpage"],
        ["SharePoint", "https://claromovilco.sharepoint.com/_layouts/15/sharepoint.aspx"],
        ["Excel destino", r"D:\...\OTsFinal\ots\REPORTES TECNICOS ALIADOS...xlsx"],
        ["Sesión SharePoint", r"OTsFinal\ots\estado.json"],
        ["Envío de correo", "Ninguno (tipo_envio=ninguno)"],
    ]), sp(10)]

    story += [seccion("3. Flujo paso a paso"), sp(6)]
    for i, paso in enumerate([
        "Login en GIR con Selenium. Configura la fecha de inicio (ayer, o viernes si es lunes).",
        "Exporta la base fibra procesada y espera hasta 60 s a que descargue.",
        "Lee la hoja 'Data', ordena por fecha ascendente, filtra regional='occidente'.",
        "Copia las columnas A-BM al Excel destino en la hoja 'Procesada', a partir de la última fila con datos.",
        "Extiende las fórmulas de las columnas BO-BR hasta la última fila de datos.",
        "Lee las OTs de la hoja 'OTs' del Excel destino.",
        "Con Playwright y la sesión SharePoint guardada, busca cada OT en el buscador de SharePoint.",
        "Descarga el documento Word encontrado, cuenta las imágenes dentro del documento.",
        "Si tiene ≥3 imágenes, agrega la OT a la lista de 'cumplidas'.",
        "Al final, escribe todas las OTs cumplidas en la hoja 'cruce' con estado='Entregado'.",
    ], 1):
        story += [bp(f"Paso {i}: {paso}")]
    story += [sp(10)]

    story += [seccion("4. Errores frecuentes y soluciones"), sp(6)]
    story += [tabla_errores([
        ["'chromedriver.exe not found'",
         "La ruta al chromedriver no coincide",
         r"Verificar que existe C:\chromedriver-win64\chromedriver.exe y que la versión coincide con Chrome instalado."],
        ["'No se encontró estado.json'",
         "La sesión de SharePoint no está guardada",
         r"Ejecutar guardar_sesion.py en la carpeta OTsFinal\ots\ para guardar la sesión de SharePoint."],
        ["'Sesión de Microsoft expiró'",
         "El token de SharePoint venció",
         r"Ejecutar guardar_sesion.py de nuevo para renovar el archivo estado.json."],
        ["'No se encontró archivo descargado'",
         "GIR tardó más de 60 s en generar el export",
         "Aumentar el tiempo de espera en el loop de espera del archivo."],
        ["OTs no se encuentran en SharePoint",
         "El nombre del documento no contiene el número de OT o el tipo es Excel en vez de Word",
         "El script tiene 4 estrategias de búsqueda. Si falla, verificar manualmente en SharePoint que el documento existe con ese número."],
        ["Error de openpyxl al abrir el Excel destino",
         "El Excel tiene características no soportadas (tablas pivot complejas)",
         "El script tiene fallback con pandas. Si sigue fallando, abrir el Excel manualmente y guardar como copia."],
    ])]
    make_pdf("08_OTs_Final.pdf", story)

doc_ots()


# ═══════════════════════════════════════════════════════════════════════════
# 9. SIMPLE AUT
# ═══════════════════════════════════════════════════════════════════════════
def doc_simple():
    story = []
    story += [banner("SIMPLE AUT — CLARO OCCIDENTE",
                     "Automatización · SIMPLE\\autSimple\\simpeaut.py", HexColor("#1E8449")), sp(16)]

    story += [seccion("1. Descripción"), sp(6)]
    story += [p("Descarga la base fibra procesada del sistema GIR, la procesa con macros de Excel "
                "(Boton_Reducir_BD, Tec_sin_iniciar, Guardar_Historico), copia el histórico del día "
                "al archivo de incidentes, y finalmente sube los datos a la base de datos MySQL "
                "ejecutando los scripts auxiliares subir_datos_tb_espejo.py y codigo_simple.py. "
                "No envía correo."), sp(10)]

    story += [seccion("2. Archivos fuente"), sp(6)]
    story += [tabla_info([
        ["Ruta principal", r"D:\...\SIMPLE\autSimple\simpeaut.py"],
        ["Dependencias Python", "selenium, pandas, openpyxl, win32com, mysql-connector-python"],
        ["Chromedriver", r"C:\chromedriver-win64\chromedriver.exe"],
        ["URL GIR", "https://reportinggir.claro.com.co/ReportingGIR/loginpage"],
        ["Archivo de macros", r"D:\...\Escritorio\Macros base fibra_3 - copia.xlsm"],
        ["Archivo incidentes", r"D:\...\SIMPLE\OTs\incidentes.xlsx"],
        ["MySQL host", "10.108.34.32:33063 (base de datos: ccot)"],
        ["Scripts auxiliares", r"SIMPLE\subir_datos\subir_datos_tb_espejo.py / SIMPLE\backup\codigo_simple.py"],
        ["Envío de correo", "Ninguno (tipo_envio=ninguno)"],
    ]), sp(10)]

    story += [seccion("3. Flujo paso a paso"), sp(6)]
    for i, paso in enumerate([
        "Login en GIR con Selenium y descarga la base fibra procesada.",
        "Lee la hoja 'Data', ordena por fecha, filtra regional='occidente'.",
        "Copia los datos a la hoja 'WFM' del archivo de macros (sin borrar botones/macros).",
        "Ejecuta las 3 macros: Boton_Reducir_BD, Tec_sin_iniciar, Guardar_Historico.",
        "Lee el histórico generado y copia las filas del día actual al archivo de incidentes.",
        "Verifica si la tabla MySQL ccot.espejo tiene datos; si sí, la trunca.",
        "Ejecuta subir_datos_tb_espejo.py para cargar los datos.",
        "Ejecuta codigo_simple.py.",
        "Verifica que los datos quedaron en MySQL.",
    ], 1):
        story += [bp(f"Paso {i}: {paso}")]
    story += [sp(10)]

    story += [seccion("4. Errores frecuentes y soluciones"), sp(6)]
    story += [tabla_errores([
        ["'No se encontró el archivo de macros'",
         "La ruta al .xlsm cambió",
         r"Verificar que existe D:\...\Macros base fibra_3 - copia.xlsm y actualizar macro_path en el script."],
        ["Error al ejecutar macro 'Boton_Reducir_BD'",
         "El nombre de la macro cambió o el archivo tiene protección",
         "Abrir el Excel, verificar que las macros existen con ese nombre y que están habilitadas."],
        ["'Error en proceso MySQL: Can't connect'",
         "El servidor MySQL no está accesible desde la red",
         "Verificar conectividad a 10.108.34.32:33063. Este servidor es interno y solo accesible desde la red de Claro."],
        ["'No se encontró el archivo de incidentes'",
         "La ruta al incidentes.xlsx cambió",
         r"Verificar que existe D:\...\SIMPLE\OTs\incidentes.xlsx y actualizar inc_path."],
        ["La hoja 'WFM' no existe en el xlsm",
         "El archivo de macros fue reemplazado por uno diferente",
         "Verificar que el xlsm tiene la hoja 'WFM' y que no está protegida."],
        ["'No se encontró la columna Date'",
         "El nombre de la columna en la base fibra cambió",
         "Revisar el archivo descargado y actualizar el nombre de columna en sort_downloaded_basefibra()."],
    ])]
    make_pdf("09_Simple_Aut.pdf", story)

doc_simple()


# ═══════════════════════════════════════════════════════════════════════════
# MAIN — generar todos
# ═══════════════════════════════════════════════════════════════════════════
print(f"\nDocumentacion generada en: {OUTPUT_DIR}")
print(f"Total de archivos: {len(os.listdir(OUTPUT_DIR))} PDFs")
