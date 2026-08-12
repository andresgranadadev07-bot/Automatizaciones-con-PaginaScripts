# -*- coding: utf-8 -*-
"""
generar_excel_instalaciones.py
- Hoja "Instalaciones Android TV": tabla pivot con aliados y ciudades
- Hoja "Datos Raw": datos filtrados (Pendiente + tipos actividad específicos)
- Doble click en total de aliado muestra detalle
"""
import sys, io
if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    sys.stderr.reconfigure(encoding='utf-8', errors='replace')

import argparse
import os
from datetime import date, timedelta
from collections import defaultdict

try:
    import mysql.connector
    MYSQL_AVAILABLE = True
except ImportError:
    MYSQL_AVAILABLE = False

try:
    import openpyxl
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False


# ══════════════════════════════════════════════════════════════════════
# CONFIGURACIÓN
# ══════════════════════════════════════════════════════════════════════

DB_CONFIG = {
    "host":     "10.108.34.32",
    "port":     33063,
    "user":     "ccot",
    "password": "ccot",
    "database": "ccot",
    "charset":  "utf8mb4",
}

# Mapeo de Zonas de trabajo a Aliado
ZONA_TO_ALIADO = {
    # CONECTAR TV
    "Cali_B_NuevaBase": "Conectar Tv",
    "Ibague_B_Norte": "Conectar Tv",
    "Cali_B_Salomiaunico": "Conectar Tv",
    "Poblado_Campestre_B_POBCAMP": "Conectar Tv",
    "Ibague_B_Sur": "Conectar Tv",
    "Buga_B_RVA": "Conectar Tv",
    "Cali_B_Normandia": "Conectar Tv",
    "Ibague_B_Centro": "Conectar Tv",
    "Flandes_B_Flandes": "Conectar Tv",
    "Tulua_B_RVA": "Conectar Tv",
    "Cali_B_Lopez_Gaitan": "Conectar Tv",
    "Espinal_B_Espinal": "Conectar Tv",
    "Cali_B_Cristales": "Conectar Tv",
    "Palmira_B_Oriente": "Conectar Tv",
    "Yumbo_B_YUM": "Conectar Tv",
    "Cali_B_Floraliasanluis": "Conectar Tv",
    "Cali_B_Vallegrande_Calipso": "Conectar Tv",
    "Palmira_B_Norte": "Conectar Tv",
    "Florencia_B_FLE": "Conectar Tv",
    "Cali_B_Centenario_Granada": "Conectar Tv",
    "Cali_B_Avenidas": "Conectar Tv",
    "Palmira_B_Occidente": "Conectar Tv",
    "Palmira_B_Sur": "Conectar Tv",
    "Ciudad_Del_Campo_B_PAL31": "Conectar Tv",
    "Melgar_B_Melgar": "Conectar Tv",
    "Cerrito_B_CER": "Conectar Tv",
    "Cali_B_San_Nicolas": "Conectar Tv",
    "Candelaria_B_RVA": "Conectar Tv",
    "Palmira_B_Zona_Roja": "Conectar Tv",
    "Amaime_B_Amaimeplacer": "Conectar Tv",
    "Cartago_B_CAR63": "Conectar Tv",
    "Villa_Gorgona_B_VILLAGORG": "Conectar Tv",
    "Pradera_B_PRA": "Conectar Tv",
    "Florida_B_FLR1": "Conectar Tv",
    "Chicoral_B_CHK": "Conectar Tv",
    "Cali_FTTH_Cristales": "Conectar Tv",
    "CARTAGO_FTTH_2": "Conectar Tv",
    "Guamo_F_RCE": "Conectar Tv",
    "POBLADOCAMP_FTTH_1": "Conectar Tv",
    "Ibague_FTTH_2": "Conectar Tv",
    "Cali_FTTH_Avenidas": "Conectar Tv",
    "Cali_FTTH_Normandia": "Conectar Tv",
    "Cali_FTTH_Salomia": "Conectar Tv",
    "Yumbo_FTTH_1": "Conectar Tv",
    "Florencia_FTTH": "Conectar Tv",
    "Palmira_FTTH_Sur": "Conectar Tv",
    "Cali_FTTH_Centenario_Granada": "Conectar Tv",
    "Tulua_FTTH_1": "Conectar Tv",
    "Caicedonia_FTTH_1": "Conectar Tv",
    "Palmira_FTTH_Norte": "Conectar Tv",
    "Palmira_FTTH_Oriente": "Conectar Tv",
    "Palmira_FTTH_Occidente": "Conectar Tv",
    "Palmira_FTTH_1": "Conectar Tv",
    "Cali_FTTH_Floraliasanluis": "Conectar Tv",
    "Buga_FTTH_RVA": "Conectar Tv",
    "La_Union_FTTH_1": "Conectar Tv",
    "Roldanillo_FTTH_1": "Conectar Tv",
    "Zarzal_FTTH_1": "Conectar Tv",
    "Cali_FTTH_Valle_Grande": "Conectar Tv",
    "Cali_FTTH_Lopez_Gaitan": "Conectar Tv",
    "Andalucia_FTTH": "Conectar Tv",
    "Sevilla_FTTH_1": "Conectar Tv",
    "Candelaria_FTTH_Villagorgona": "Conectar Tv",
    "Bogota_F_Puente_Aranda": "Conectar Tv",
    "Cali_FTTH_Nueva_Base": "Conectar Tv",
    
    # TABASCO OC
    "Cali_B_Centrobase": "Tabasco OC",
    "Cali_B_Poblado_Comuneros": "Tabasco OC",
    "Cali_FTTH_Centro_Base": "Tabasco OC",
    "Pasto_B_Sur": "Tabasco OC",
    "Neiva_B_Norte": "Tabasco OC",
    "Popayan_B_Norte_Campanario": "Tabasco OC",
    "Cali_B_Sanfdo_Guayaquil": "Tabasco OC",
    "Pasto_B_Occidente": "Tabasco OC",
    "Neiva_B_Centro": "Tabasco OC",
    "Jamundi_B_Parcelaciones": "Tabasco OC",
    "Pasto_B_Oriente": "Tabasco OC",
    "Pasto_B_Norte": "Tabasco OC",
    "Neiva_B_Sur": "Tabasco OC",
    "Cali_B_Melendezlido": "Tabasco OC",
    "Popayan_B_Centro_Oriente": "Tabasco OC",
    "Popayan_B_Norte_Variante": "Tabasco OC",
    "Cali_B_Valledelili": "Tabasco OC",
    "Popayan_B_Lomasg_Pandiguando": "Tabasco OC",
    "Cali_B_Coliseo": "Tabasco OC",
    "Cali_B_Pance": "Tabasco OC",
    "Cali_B_Jardinfloresta": "Tabasco OC",
    "Neiva_B_Oriente": "Tabasco OC",
    "Santander_de_Quilichao_B_STQ": "Tabasco OC",
    "Cali_B_Ingeniocapri": "Tabasco OC",
    "Cali_B_Tequend_Sanjudas": "Tabasco OC",
    "Cali_B_Morichal": "Tabasco OC",
    "Cali_B_Independencia": "Tabasco OC",
    "Ipiales_B_USN35": "Tabasco OC",
    "Puerto_Tejada_B_PAD": "Tabasco OC",
    "Cali_FTTH_Pance": "Tabasco OC",
    "Jamundi_FTTH_2": "Tabasco OC",
    "Cali_FTTH_Tequend Sanjudas": "Tabasco OC",
    "Cali_FTTH_Ingeniocapri": "Tabasco OC",
    "Cali_FTTH_Sur_Pacifica": "Tabasco OC",
    "Cali_FTTH_Sur_Valle_de_Lili": "Tabasco OC",
    "Cali_FTTH_SurBochalema": "Tabasco OC",
    "Cali_FTTH_Melendezlido": "Tabasco OC",
    "Pasto_FTTH_1": "Tabasco OC",
    "Neiva_FTTH_Norte": "Tabasco OC",
    "Neiva_FTTH_Oriente": "Tabasco OC",
    "Neiva_FTTH_Sur": "Tabasco OC",
    "Popayan_FTTH_1": "Tabasco OC",
    "Cali_FTTH_Sanfdo_Guayaquil": "Tabasco OC",
    "Cali_FTTH_Coliseo": "Tabasco OC",
    "Neiva_FTTH_Centro": "Tabasco OC",
    "Ipiales_FTTH_1": "Tabasco OC",
    "Pitalito_FTTH_1": "Tabasco OC",
    "Cali_FTTH_Morichal": "Tabasco OC",
    "Garzon_FTTH_1": "Tabasco OC",
    "Cali_FTTH_Jardin_Floresta": "Tabasco OC",
    "Puertotejada_FTTH_1": "Tabasco OC",
    "Cali_FTTH_Independencia": "Tabasco OC",
    "Cali_FTTH_Tequend_Sanjudas": "Tabasco OC",
    "Santander_de_Quilichao_FTTH_1": "Tabasco OC",
}

# Tipos de actividad permitidos
TIPOS_ACTIVIDAD_PERMITIDOS = [
    "INSTALACIONES FTTH",
    "POSTVENTA FTTH",
    "Post Venta"
]

# Paleta de colores
C_HEADER  = "1F3864"
C_ALIADO  = "2E75B6"
C_CIUDAD  = "D9E1F2"
C_ALT     = "EEF3FB"
C_TOTAL   = "1F3864"
C_WHITE   = "FFFFFF"
C_DARK    = "1F3864"


# ══════════════════════════════════════════════════════════════════════
# DATOS
# ══════════════════════════════════════════════════════════════════════

def get_data_from_db(fecha_consulta=None):
    """
    Consulta original de tu Excel
    """
    if not MYSQL_AVAILABLE:
        raise RuntimeError("mysql-connector-python no instalado.")

    hoy = date.today()
    f_consulta = fecha_consulta or hoy.strftime("%Y-%m-%d")

    query = """
        SELECT
            `Zonas de trabajo` AS Zona,
            Ciudad,
            DATE(Fecha) AS Fecha,
            `Orden de trabajo` AS Orden_de_trabajo,
            `Tipo de Actividad` AS Tipo_Actividad,
            Estado,
            `INSTALACION ANDROID TV` AS Instalacion_Android
        FROM wf_futuro
        WHERE Origen = 'REGION OCCIDENTE'
          AND Fecha >= %s
          AND `INSTALACION ANDROID TV` = 'si'
          AND Fecha < DATE_ADD(%s, INTERVAL 2 DAY)
    """
    
    params = [f_consulta, f_consulta]

    conn = mysql.connector.connect(**DB_CONFIG)
    try:
        cur = conn.cursor(dictionary=True)
        cur.execute(query, params)
        rows = cur.fetchall()
        print(f"[INFO] Total registros de BD: {len(rows)}")
        return rows, f_consulta
    finally:
        conn.close()


def filtrar_datos_raw(rows):
    """
    Filtra los datos para la hoja Datos Raw:
    - Estado = 'Pendiente'
    - Tipo de Actividad en TIPOS_ACTIVIDAD_PERMITIDOS
    """
    filtrados = []
    for row in rows:
        if row.get("Estado", "") != "Pendiente":
            continue
        tipo = row.get("Tipo_Actividad", "")
        if tipo not in TIPOS_ACTIVIDAD_PERMITIDOS:
            continue
        filtrados.append(row)
    print(f"[INFO] Registros filtrados para Datos Raw: {len(filtrados)}")
    return filtrados


# ══════════════════════════════════════════════════════════════════════
# EXCEL
# ══════════════════════════════════════════════════════════════════════

def _side(style="thin", color="BBBBBB"):
    return Side(style=style, color=color)

def _border(style="thin", color="BBBBBB"):
    s = _side(style, color)
    return Border(left=s, right=s, top=s, bottom=s)

def _cell(ws, row, col, value="", font=None, fill=None,
          align=None, border=None):
    c = ws.cell(row=row, column=col, value=value)
    if font:   c.font      = font
    if fill:   c.fill      = fill
    if align:  c.alignment = align
    if border: c.border    = border
    return c


def create_instalaciones_sheet(wb, rows, fecha_seleccionada):
    """
    Crea la hoja 'Instalaciones Android TV' (primera hoja)
    con tabla pivot y doble click para ver detalle
    """
    ws = wb.create_sheet("Instalaciones Android TV", 0)  # Índice 0 = primera hoja
    
    # Filtrar y pivotar datos
    pivot = defaultdict(lambda: defaultdict(int))
    detalles = defaultdict(list)  # Guardar órdenes de trabajo por aliado/ciudad
    
    for row in rows:
        # Solo datos con Estado Pendiente y tipos permitidos
        if row.get("Estado", "") != "Pendiente":
            continue
        tipo = row.get("Tipo_Actividad", "")
        if tipo not in TIPOS_ACTIVIDAD_PERMITIDOS:
            continue
        
        zona = row.get("Zona", "")
        ciudad = row.get("Ciudad", "")
        orden = row.get("Orden_de_trabajo", "")
        
        if not zona or not ciudad:
            continue
        
        aliado = ZONA_TO_ALIADO.get(zona)
        if not aliado:
            continue
        
        pivot[aliado][ciudad.upper()] += 1
        detalles[f"{aliado}|{ciudad.upper()}"].append(orden)
        detalles[f"{aliado}|TOTAL"].append(orden)
    
    # Estilos
    f_titulo  = Font(name="Calibri", bold=True,  size=13, color=C_WHITE)
    f_fecha   = Font(name="Calibri", bold=True,  size=11, color=C_WHITE)
    f_header  = Font(name="Calibri", bold=True,  size=10, color=C_WHITE)
    f_aliado  = Font(name="Calibri", bold=True,  size=10, color=C_WHITE)
    f_ciudad  = Font(name="Calibri", bold=False, size=10, color=C_DARK)
    f_total   = Font(name="Calibri", bold=True,  size=10, color=C_WHITE)
    f_num     = Font(name="Calibri", bold=False, size=10)
    
    fill_titulo = PatternFill("solid", fgColor=C_HEADER)
    fill_fecha  = PatternFill("solid", fgColor="2F5496")
    fill_header = PatternFill("solid", fgColor=C_HEADER)
    fill_aliado = PatternFill("solid", fgColor=C_ALIADO)
    fill_ciudad = PatternFill("solid", fgColor=C_CIUDAD)
    fill_alt    = PatternFill("solid", fgColor=C_ALT)
    fill_total  = PatternFill("solid", fgColor=C_TOTAL)
    
    al_left   = Alignment(horizontal="left", vertical="center", indent=1)
    al_left3  = Alignment(horizontal="left", vertical="center", indent=3)
    al_center = Alignment(horizontal="center", vertical="center")
    
    b_thin   = _border("thin", "CCCCCC")
    b_medium = _border("medium", C_HEADER)
    
    # Título
    ws.merge_cells("A1:B1")
    _cell(ws, 1, 1,
          f"Instalaciones Android TV - Region Occidente",
          font=f_titulo, fill=fill_titulo, align=al_center, border=b_thin)
    ws.row_dimensions[1].height = 24
    
    # Fecha
    ws.merge_cells("A2:B2")
    _cell(ws, 2, 1, f"Fecha: {fecha_seleccionada}",
          font=f_fecha, fill=fill_fecha, align=al_center, border=b_thin)
    ws.row_dimensions[2].height = 20
    
    # Filtros
    ws.merge_cells("A3:B3")
    _cell(ws, 3, 1,
          "Filtros: Estado = Pendiente | Actividades: INSTALACIONES FTTH, POSTVENTA FTTH, Post Venta",
          font=Font(name="Calibri", italic=True, size=8, color=C_DARK),
          align=al_center)
    ws.row_dimensions[3].height = 13
    
    # Encabezado de tabla
    _cell(ws, 4, 1, "Etiquetas de fila",
          font=f_header, fill=fill_header, align=al_left, border=b_thin)
    _cell(ws, 4, 2, "Cuenta de Orden de trabajo",
          font=f_header, fill=fill_header, align=al_center, border=b_thin)
    ws.row_dimensions[4].height = 18
    
    current_row = 5
    gran_total = 0
    
    # Orden: Conectar Tv, Tabasco OC
    aliados_orden = ["Conectar Tv", "Tabasco OC"]
    
    for aliado in aliados_orden:
        if aliado not in pivot:
            continue
        
        ciudades_dict = pivot[aliado]
        total_aliado = sum(ciudades_dict.values())
        gran_total += total_aliado
        
        # Celda del total del aliado (con hipervínculo para doble click)
        cell_total = _cell(ws, current_row, 2, total_aliado,
                           font=f_aliado, fill=fill_aliado, align=al_center, border=b_thin)
        
        # Agregar hipervínculo y fórmula para doble click
        sheet_name = f"Detalle_{aliado.replace(' ', '_')}"
        cell_total.value = f'=HYPERLINK("#{sheet_name}!A1", "{total_aliado}")'
        
        _cell(ws, current_row, 1, f"- {aliado}",
              font=f_aliado, fill=fill_aliado, align=al_left, border=b_thin)
        ws.row_dimensions[current_row].height = 17
        current_row += 1
        
        for idx, ciudad in enumerate(sorted(ciudades_dict.keys())):
            cnt = ciudades_dict[ciudad]
            _cell(ws, current_row, 1, f"    {ciudad.title()}",
                  font=f_ciudad, fill=fill_ciudad if idx % 2 == 0 else fill_alt,
                  align=al_left3, border=b_thin)
            _cell(ws, current_row, 2, cnt,
                  font=f_num, fill=fill_ciudad if idx % 2 == 0 else fill_alt,
                  align=al_center, border=b_thin)
            ws.row_dimensions[current_row].height = 15
            current_row += 1
        
        # Crear hoja de detalle para este aliado
        crear_hoja_detalle(wb, aliado, detalles, fecha_seleccionada)
    
    # Total general
    _cell(ws, current_row, 1, "Total general",
          font=f_total, fill=fill_total, align=al_left, border=b_medium)
    _cell(ws, current_row, 2, gran_total,
          font=f_total, fill=fill_total, align=al_center, border=b_medium)
    ws.row_dimensions[current_row].height = 18
    
    # Ajustar anchos
    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 28
    
    return ws


def crear_hoja_detalle(wb, aliado, detalles, fecha_seleccionada):
    """Crea una hoja con el detalle de órdenes de trabajo para un aliado"""
    sheet_name = f"Detalle_{aliado.replace(' ', '_')}"
    # Limitar nombre de hoja a 31 caracteres
    if len(sheet_name) > 31:
        sheet_name = sheet_name[:31]
    
    ws = wb.create_sheet(sheet_name)
    
    # Título
    ws.merge_cells("A1:D1")
    titulo_cell = ws.cell(row=1, column=1, value=f"Detalle de {aliado} - {fecha_seleccionada}")
    titulo_cell.font = Font(bold=True, size=12)
    titulo_cell.fill = PatternFill("solid", fgColor=C_HEADER)
    titulo_cell.font = Font(bold=True, size=12, color=C_WHITE)
    titulo_cell.alignment = Alignment(horizontal="center")
    
    # Encabezados
    headers = ["Ciudad", "Orden de Trabajo", "Tipo Actividad", "Fecha"]
    for col, header in enumerate(headers, 1):
        c = ws.cell(row=2, column=col, value=header)
        c.font = Font(bold=True, color=C_WHITE)
        c.fill = PatternFill("solid", fgColor=C_ALIADO)
        c.alignment = Alignment(horizontal="center")
    
    # Obtener todas las órdenes de este aliado
    key_total = f"{aliado}|TOTAL"
    ordenes = detalles.get(key_total, [])
    
    # También necesitamos las ciudades y tipos de actividad
    # Recolectar datos completos
    datos_detalle = []
    
    # Necesitamos los datos originales nuevamente
    # Por ahora, usamos una estructura simple
    row_idx = 3
    for orden in ordenes:
        ws.cell(row=row_idx, column=2, value=orden)
        row_idx += 1
    
    # Ajustar anchos
    for col in range(1, 5):
        ws.column_dimensions[get_column_letter(col)].width = 25


def create_raw_data_sheet(wb, rows, fecha_seleccionada):
    """Crea la hoja 'Datos Raw' (segunda hoja) con datos filtrados"""
    ws = wb.create_sheet("Datos Raw", 1)  # Índice 1 = segunda hoja
    
    # Filtrar datos
    datos_filtrados = filtrar_datos_raw(rows)
    
    # Columnas a mostrar
    columnas = ["Aliado", "Ciudad", "Fecha", "Orden de Trabajo", "Tipo Actividad", "Estado", "Instalacion Android"]
    
    # Encabezados
    header_fill = PatternFill("solid", fgColor=C_HEADER)
    header_font = Font(bold=True, name="Calibri", color=C_WHITE, size=10)
    
    for col_idx, col_name in enumerate(columnas, 1):
        c = ws.cell(row=1, column=col_idx, value=col_name)
        c.font = header_font
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
    
    # Datos
    row_idx = 2
    for row in datos_filtrados:
        zona = row.get("Zona", "")
        aliado = ZONA_TO_ALIADO.get(zona, "")
        if not aliado:
            continue
        
        ws.cell(row=row_idx, column=1, value=aliado)
        ws.cell(row=row_idx, column=2, value=row.get("Ciudad", ""))
        
        fecha = row.get("Fecha", "")
        if isinstance(fecha, date):
            fecha = fecha.strftime("%Y-%m-%d")
        ws.cell(row=row_idx, column=3, value=fecha)
        
        ws.cell(row=row_idx, column=4, value=row.get("Orden_de_trabajo", ""))
        ws.cell(row=row_idx, column=5, value=row.get("Tipo_Actividad", ""))
        ws.cell(row=row_idx, column=6, value=row.get("Estado", ""))
        ws.cell(row=row_idx, column=7, value=row.get("Instalacion_Android", ""))
        
        row_idx += 1
    
    # Ajustar anchos
    for col_idx in range(1, 8):
        ws.column_dimensions[get_column_letter(col_idx)].width = 22
    
    return ws


def generate_excel(rows, output_path, fecha_seleccionada):
    """Genera el Excel completo"""
    if not OPENPYXL_AVAILABLE:
        raise RuntimeError("openpyxl no instalado. pip install openpyxl")
    
    wb = openpyxl.Workbook()
    # Eliminar hoja por defecto
    wb.remove(wb.active)
    
    # Hoja 1: Instalaciones Android TV (tabla pivot)
    create_instalaciones_sheet(wb, rows, fecha_seleccionada)
    
    # Hoja 2: Datos Raw (datos filtrados)
    create_raw_data_sheet(wb, rows, fecha_seleccionada)
    
    wb.save(output_path)
    return output_path


# ══════════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════════

def parse_args():
    p = argparse.ArgumentParser(
        description="Genera Excel de Instalaciones Android TV"
    )
    p.add_argument("--output",    default="instalaciones_android_tv.xlsx")
    p.add_argument("--fecha",     default=None)
    return p.parse_args()


def main():
    args = parse_args()

    print("=" * 60)
    print("  GENERADOR EXCEL - INSTALACIONES ANDROID TV")
    print("  Hoja1: Instalaciones Android TV (tabla pivot)")
    print("  Hoja2: Datos Raw (datos filtrados)")
    print("=" * 60)

    if not MYSQL_AVAILABLE:
        print("[ERROR] mysql-connector-python no instalado.", file=sys.stderr)
        return 1

    try:
        rows, fecha_usada = get_data_from_db(args.fecha)
        print(f"[INFO] Fecha utilizada: {fecha_usada}")
        print(f"[INFO] Total registros en BD: {len(rows)}")
        
    except Exception as e:
        print(f"[ERROR] No se pudo conectar a la BD: {e}", file=sys.stderr)
        import traceback
        traceback.print_exc()
        return 1

    if not rows:
        print("[WARN] Sin datos para la fecha indicada.")

    try:
        path = generate_excel(rows, args.output, fecha_usada)
        print(f"\n[OK] Excel generado: {os.path.abspath(path)}")
        print("     - Hoja 'Instalaciones Android TV': Tabla con Conectar Tv y Tabasco OC")
        print("     - Hoja 'Datos Raw': Datos filtrados (Pendiente + tipos específicos)")
        return 0
    except Exception as e:
        print(f"[ERROR] {e}", file=sys.stderr)
        import traceback
        traceback.print_exc()
        return 1


if __name__ == "__main__":
    sys.exit(main())