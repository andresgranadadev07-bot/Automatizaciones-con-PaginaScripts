"""
Script: generar_resumen_mejorado.py
Genera la hoja "Resumen" con gráficas estilo Power BI.
AUTO-DETECTA cualquier archivo .xlsx en la carpeta.
"""

import pandas as pd
import openpyxl
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import Series
import os
import glob

# ── AUTO-DETECCIÓN del archivo Excel ────────────────────────────────────────
carpeta_actual = os.path.dirname(os.path.abspath(__file__))
archivos_xlsx = glob.glob(os.path.join(carpeta_actual, '*.xlsx'))

if not archivos_xlsx:
    raise FileNotFoundError(f"❌ No se encontró ningún archivo .xlsx en:\n{carpeta_actual}")

# Usar el primer archivo .xlsx encontrado
EXCEL_FILE = archivos_xlsx[0]
print(f"✅ Usando archivo: {os.path.basename(EXCEL_FILE)}")

SHEET_DATA = 'Procesada'
SHEET_OUT = 'Resumen'

# Filtros (ajusta estos valores según tu dashboard)
ALIADO_FILTRO = 'TABASCO'
APLICA_FILTRO = 'Mantenimiento'

# Colores profesionales
COLOR_VERDE_ENTREGADO = 'FF2E8B57'
COLOR_ROJO_NO_ENTREGADO = 'FFDC143C'
COLOR_AMARILLO_ERROR = 'FFFFD700'
COLOR_HEADER = 'FF1F3864'

def all_border():
    s = Side(style='thin')
    return Border(top=s, bottom=s, left=s, right=s)

def header_cell(ws, row, col, value, bg=COLOR_HEADER, fg='FFFFFFFF'):
    c = ws.cell(row=row, column=col, value=value)
    c.font = Font(bold=True, color=fg, size=11, name='Calibri')
    c.fill = PatternFill('solid', fgColor=bg)
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.border = all_border()
    return c

def data_cell(ws, row, col, value, bg='FFFFFFFF', fg='FF000000', bold=False, align='center', num_fmt=None):
    c = ws.cell(row=row, column=col, value=value)
    c.font = Font(color=fg, size=10, name='Calibri', bold=bold)
    c.fill = PatternFill('solid', fgColor=bg)
    c.alignment = Alignment(horizontal=align, vertical='center')
    c.border = all_border()
    if num_fmt:
        c.number_format = num_fmt
    return c

# ── Leer y procesar datos ──────────────────────────────────────────────────
print("Leyendo datos de la hoja Procesada...")
df = pd.read_excel(EXCEL_FILE, sheet_name=SHEET_DATA)

# Filtrar
mask = (df['aliado'] == ALIADO_FILTRO) & (df['Aplica '] == APLICA_FILTRO)
tab = df[mask].copy()

if len(tab) == 0:
    raise ValueError(f"⚠️ No hay datos para {ALIADO_FILTRO} / {APLICA_FILTRO}")

# Normalizar fechas
tab['fecha_fin'] = pd.to_datetime(tab['fecha_fin'], errors='coerce')
tab['dia_fin'] = tab['fecha_fin'].dt.day

# ── Cálculos principales ─────────────────────────────────────────────────────
total = len(tab)
ent = (tab['Entregado'] == 'Entregado').sum()
no_ent = (tab['Entregado'] == 'No entregado').sum()
err = (tab['Entregado'] == 'Error cierre de aliado').sum()

# Causa de falla
causa_df = (tab.groupby('xca_cause')['ot']
            .count()
            .reset_index()
            .rename(columns={'ot': 'OT'})
            .sort_values('OT', ascending=False)
            .head(10))

# Por mes + estado
mes_df = (tab.groupby(['mes ', 'Entregado'])['ot']
          .count()
          .unstack(fill_value=0)
          .reset_index()
          .rename(columns={'mes ': 'MES'}))
for col in ['Entregado', 'Error cierre de aliado', 'No entregado']:
    if col not in mes_df.columns:
        mes_df[col] = 0
mes_df = mes_df.sort_values('MES')
mes_df['Total'] = mes_df[['Entregado', 'Error cierre de aliado', 'No entregado']].sum(axis=1)

# Por día (último mes)
max_mes = tab['mes '].max()
last_mes = tab[tab['mes '] == max_mes].copy()
dia_df = (last_mes.groupby(['dia_fin', 'Entregado'])['ot']
          .count()
          .unstack(fill_value=0)
          .reset_index()
          .rename(columns={'dia_fin': 'DIA'}))
for col in ['Entregado', 'No entregado']:
    if col not in dia_df.columns:
        dia_df[col] = 0
dia_df = dia_df.sort_values('DIA').dropna(subset=['DIA'])
dia_df['DIA'] = dia_df['DIA'].astype(int)

# ── Abrir workbook y limpiar hoja Resumen ──────────────────────────────────
print("Escribiendo hoja Resumen con gráficas...")
wb = load_workbook(EXCEL_FILE)
if SHEET_OUT in wb.sheetnames:
    del wb[SHEET_OUT]
ws = wb.create_sheet(SHEET_OUT, 0)

# ── Título principal ────────────────────────────────────────────────────────
ws.merge_cells('A1:P1')
ws['A1'] = f'SEGUIMIENTO REPORTES TECNICOS R3 — {ALIADO_FILTRO} / {APLICA_FILTRO}'
ws['A1'].font = Font(bold=True, size=16, color='FFFFFFFF', name='Calibri')
ws['A1'].fill = PatternFill('solid', fgColor=COLOR_HEADER)
ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
ws.row_dimensions[1].height = 35

# ── Tabla 1: Resumen Aliado (A3:C9) ─────────────────────────────────────────
R = 3
header_cell(ws, R, 1, 'ALIADO')
header_cell(ws, R, 2, 'OT')
header_cell(ws, R, 3, '%')
data_cell(ws, R+1, 1, f'☐ {ALIADO_FILTRO}', bold=True)
data_cell(ws, R+1, 2, total, num_fmt='#,##0')
data_cell(ws, R+1, 3, 1.0, num_fmt='0.00%')
for i, (lbl, val, pct) in enumerate([('Entregado', ent, ent/total), ('No entregado', no_ent, no_ent/total), ('Error cierre de aliado', err, err/total)]):
    data_cell(ws, R+2+i, 1, f'   {lbl}', align='left')
    data_cell(ws, R+2+i, 2, val, num_fmt='#,##0')
    data_cell(ws, R+2+i, 3, pct, num_fmt='0.00%')
data_cell(ws, R+5, 1, 'Total', bold=True)
data_cell(ws, R+5, 2, total, bold=True, num_fmt='#,##0')
data_cell(ws, R+5, 3, 1.0, bold=True, num_fmt='0.00%')

# ── Tabla 2: Causa de Falla (E3:G...) ───────────────────────────────────────
C = 5
header_cell(ws, R, C, 'CAUSA DE FALLA')
header_cell(ws, R, C+1, 'OT')
header_cell(ws, R, C+2, '%')
for idx, row in causa_df.iterrows():
    row_num = R + 1 + list(causa_df.index).index(idx)
    data_cell(ws, row_num, C, row['xca_cause'], align='left')
    data_cell(ws, row_num, C+1, int(row['OT']), num_fmt='#,##0')
    data_cell(ws, row_num, C+2, row['OT']/total, num_fmt='0.00%')
last_r = R + 1 + len(causa_df)
data_cell(ws, last_r, C, 'Total', bold=True)
data_cell(ws, last_r, C+1, total, bold=True, num_fmt='#,##0')
data_cell(ws, last_r, C+2, 1.0, bold=True, num_fmt='0.00%')

# ── Tabla 3: Ciudad (I3:K...) ───────────────────────────────────────────────
C = 9
header_cell(ws, R, C, 'CIUDAD')
header_cell(ws, R, C+1, 'No entregado')
header_cell(ws, R, C+2, 'Total')
ciudad_no = (tab[tab['Entregado'] == 'No entregado']
             .groupby('ciudad')['ot'].count()
             .reset_index()
             .rename(columns={'ot': 'No entregado'})
             .sort_values('No entregado', ascending=False))
for i, row in ciudad_no.iterrows():
    data_cell(ws, R+1+i, C, row['ciudad'])
    data_cell(ws, R+1+i, C+1, int(row['No entregado']))
    data_cell(ws, R+1+i, C+2, int(row['No entregado']))
total_no = ciudad_no['No entregado'].sum() if len(ciudad_no) > 0 else 0
data_cell(ws, R+1+len(ciudad_no), C, 'Total', bold=True)
data_cell(ws, R+1+len(ciudad_no), C+1, int(total_no), bold=True)
data_cell(ws, R+1+len(ciudad_no), C+2, int(total_no), bold=True)

# ── Datos para gráficas (fila 25 en adelante) ──────────────────────────────
data_start_row = 25

# ==================== GRÁFICA 1: POR MES (Apilada) ====================
mes_start_col = 1
# Encabezados
ws.cell(row=data_start_row, column=mes_start_col, value='MES')
ws.cell(row=data_start_row, column=mes_start_col+1, value='Entregado')
ws.cell(row=data_start_row, column=mes_start_col+2, value='Error cierre de aliado')
ws.cell(row=data_start_row, column=mes_start_col+3, value='No entregado')
for col_idx in range(4):
    ws.cell(row=data_start_row, column=mes_start_col+col_idx).font = Font(bold=True)

# Datos
for j, row in mes_df.iterrows():
    r = data_start_row + 1 + j
    ws.cell(row=r, column=mes_start_col, value=int(row['MES']))
    ws.cell(row=r, column=mes_start_col+1, value=int(row.get('Entregado', 0)))
    ws.cell(row=r, column=mes_start_col+2, value=int(row.get('Error cierre de aliado', 0)))
    ws.cell(row=r, column=mes_start_col+3, value=int(row.get('No entregado', 0)))

# Crear gráfica apilada
chart_mes = BarChart()
chart_mes.type = 'col'
chart_mes.grouping = 'stacked'
chart_mes.overlap = 100
chart_mes.title = "GRAFICA POR MES"
chart_mes.y_axis.title = "OT"
chart_mes.x_axis.title = "MES"
chart_mes.width = 18
chart_mes.height = 10

# Categorías (MES)
cats_mes = Reference(ws, min_col=mes_start_col, min_row=data_start_row+1, max_row=data_start_row+len(mes_df))
chart_mes.set_categories(cats_mes)

# Agregar series manualmente
series_config = [
    ('Entregado', COLOR_VERDE_ENTREGADO, mes_start_col+1),
    ('Error cierre de aliado', COLOR_AMARILLO_ERROR, mes_start_col+2),
    ('No entregado', COLOR_ROJO_NO_ENTREGADO, mes_start_col+3)
]

for title, color, col_idx in series_config:
    data_ref = Reference(ws, min_col=col_idx, min_row=data_start_row, max_row=data_start_row+len(mes_df))
    # Crear la serie manualmente
    series = Series(data_ref, title=title)
    series.graphicalProperties.solidFill = color
    series.dLbls = DataLabelList()
    series.dLbls.showVal = True
    chart_mes.append(series)

ws.add_chart(chart_mes, 'A15')

# ==================== GRÁFICA 2: POR DIA (Agrupada) ====================
dia_start_col = 7
# Encabezados
ws.cell(row=data_start_row, column=dia_start_col, value='DIA')
ws.cell(row=data_start_row, column=dia_start_col+1, value='Entregado')
ws.cell(row=data_start_row, column=dia_start_col+2, value='No entregado')
for col_idx in range(3):
    ws.cell(row=data_start_row, column=dia_start_col+col_idx).font = Font(bold=True)

# Datos
for j, row in dia_df.iterrows():
    r = data_start_row + 1 + j
    ws.cell(row=r, column=dia_start_col, value=int(row['DIA']))
    ws.cell(row=r, column=dia_start_col+1, value=int(row.get('Entregado', 0)))
    ws.cell(row=r, column=dia_start_col+2, value=int(row.get('No entregado', 0)))

# Crear gráfica agrupada
chart_dia = BarChart()
chart_dia.type = 'col'
chart_dia.grouping = 'clustered'
chart_dia.title = "GRAFICA POR DIA"
chart_dia.y_axis.title = "OT"
chart_dia.x_axis.title = "DIA FIN DEL MANTENIMIENTO"
chart_dia.width = 18
chart_dia.height = 10

# Categorías (DIA)
cats_dia = Reference(ws, min_col=dia_start_col, min_row=data_start_row+1, max_row=data_start_row+len(dia_df))
chart_dia.set_categories(cats_dia)

# Agregar series manualmente
series_dia_config = [
    ('Entregado', COLOR_VERDE_ENTREGADO, dia_start_col+1),
    ('No entregado', COLOR_ROJO_NO_ENTREGADO, dia_start_col+2)
]

for title, color, col_idx in series_dia_config:
    data_ref = Reference(ws, min_col=col_idx, min_row=data_start_row, max_row=data_start_row+len(dia_df))
    series = Series(data_ref, title=title)
    series.graphicalProperties.solidFill = color
    series.dLbls = DataLabelList()
    series.dLbls.showVal = True
    chart_dia.append(series)

ws.add_chart(chart_dia, 'I15')

# ── Ajustes finales ─────────────────────────────────────────────────────────
col_widths = {1:22, 2:8, 3:8, 4:2, 5:32, 6:8, 7:8, 8:2, 9:14, 10:14, 11:8, 12:2}
for col, w in col_widths.items():
    ws.column_dimensions[get_column_letter(col)].width = w

ws.freeze_panes = 'A3'

# Opcional: ocultar filas de datos auxiliares
for r in range(data_start_row, data_start_row + max(len(mes_df), len(dia_df)) + 2):
    ws.row_dimensions[r].hidden = True

print("Guardando archivo...")
wb.save(EXCEL_FILE)
print(f"\n✅ ¡COMPLETADO! Hoja '{SHEET_OUT}' generada en:\n   {EXCEL_FILE}")
print(f"\n📊 Resumen de datos ({ALIADO_FILTRO} / {APLICA_FILTRO}):")
print(f"   Total OT: {total:,}")
print(f"   Entregado: {ent:,} ({ent/total:.1%})")
print(f"   No entregado: {no_ent} ({no_ent/total:.1%})")
print(f"   Error cierre: {err} ({err/total:.1%})")