"""
Script: generar_resumen.py
Uso: python generar_resumen.py
Genera la hoja "Resumen" en el archivo Excel con tablas resumen y graficas
replicando el dashboard Power BI de Seguimiento Reportes Tecnicos R3.

Para actualizar: simplemente vuelve a ejecutar este script.
Los datos se leen de la hoja "Procesada" y se regenera la hoja "Resumen".
"""

import pandas as pd
import openpyxl
from openpyxl import load_workbook
from openpyxl.styles import (Font, PatternFill, Alignment, Border, Side,
                              GradientFill)
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.series import SeriesLabel
from openpyxl.chart.label import DataLabelList
import sys
import os

# ── Config ──────────────────────────────────────────────────────────────────
EXCEL_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                          'TABLERO_R3_REPORTES_TECNICOS_ALIADOS11PRUEBAS_-_nuevo.xlsx')
SHEET_DATA = 'Procesada'
SHEET_OUT  = 'Resumen'

# Filtros que coinciden con el panel de Power BI (ajustar si cambia el aliado/filtro)
ALIADO_FILTRO = 'TABASCO'
APLICA_FILTRO = 'Mantenimiento'

# Colores del dashboard
COLOR_ROJO    = 'FFC00000'   # rojo oscuro Power BI
COLOR_VERDE   = 'FF375623'   # verde oscuro
COLOR_VERDE2  = 'FF70AD47'   # verde claro para entregado
COLOR_AMARILLO= 'FFFFC000'
COLOR_GRIS    = 'FFD9D9D9'
COLOR_HEADER  = 'FF1F3864'   # azul marino encabezado
COLOR_BLANCO  = 'FFFFFFFF'
COLOR_ROJO_GRAFICAS = 'FFFF0000'
COLOR_VERDE_GRAFICAS = 'FF00B050'

def thin_border(top=False, bottom=False, left=False, right=False):
    s = Side(style='thin')
    return Border(
        top=s if top else None,
        bottom=s if bottom else None,
        left=s if left else None,
        right=s if right else None
    )

def all_border():
    s = Side(style='thin')
    return Border(top=s, bottom=s, left=s, right=s)

def header_cell(ws, row, col, value, bg=COLOR_HEADER, fg=COLOR_BLANCO, bold=True, size=10, align='center'):
    c = ws.cell(row=row, column=col, value=value)
    c.font = Font(bold=bold, color=fg, size=size, name='Calibri')
    c.fill = PatternFill('solid', fgColor=bg)
    c.alignment = Alignment(horizontal=align, vertical='center', wrap_text=True)
    c.border = all_border()
    return c

def data_cell(ws, row, col, value, bg=COLOR_BLANCO, fg='FF000000', bold=False,
              align='center', num_fmt=None):
    c = ws.cell(row=row, column=col, value=value)
    c.font = Font(color=fg, size=10, name='Calibri', bold=bold)
    c.fill = PatternFill('solid', fgColor=bg)
    c.alignment = Alignment(horizontal=align, vertical='center')
    c.border = all_border()
    if num_fmt:
        c.number_format = num_fmt
    return c

# ────────────────────────────────────────────────────────────────────────────

print("Leyendo datos de la hoja Procesada...")
df = pd.read_excel(EXCEL_FILE, sheet_name=SHEET_DATA)

# Filtrar
mask = (df['aliado'] == ALIADO_FILTRO) & (df['Aplica '] == APLICA_FILTRO)
tab = df[mask].copy()

# Normalizar fechas
tab['fecha_fin'] = pd.to_datetime(tab['fecha_fin'], errors='coerce')
tab['dia_fin'] = tab['fecha_fin'].dt.day

# ── Cálculos principales ─────────────────────────────────────────────────────
total = len(tab)
ent   = (tab['Entregado'] == 'Entregado').sum()
no_ent= (tab['Entregado'] == 'No entregado').sum()
err   = (tab['Entregado'] == 'Error cierre de aliado').sum()

pct_ent  = ent/total if total else 0
pct_no   = no_ent/total if total else 0
pct_err  = err/total if total else 0

# Causa de falla
causa_df = (tab.groupby('xca_cause')['ot']
              .count()
              .reset_index()
              .rename(columns={'ot':'OT'})
              .sort_values('OT', ascending=False)
              .head(10))
causa_df['%'] = causa_df['OT'] / total

# Por mes + estado
mes_df = (tab.groupby(['mes ', 'Entregado'])['ot']
             .count()
             .unstack(fill_value=0)
             .reset_index()
             .rename(columns={'mes ':'MES'}))
# Asegurar columnas
for col in ['Entregado', 'Error cierre de aliado', 'No entregado']:
    if col not in mes_df.columns:
        mes_df[col] = 0
mes_df = mes_df.sort_values('MES')
mes_df['Total'] = mes_df[['Entregado','Error cierre de aliado','No entregado']].sum(axis=1)

# Ciudad - No entregados
ciudad_no = (tab[tab['Entregado'] == 'No entregado']
             .groupby('ciudad')['ot'].count()
             .reset_index()
             .rename(columns={'ot':'No entregado'})
             .sort_values('No entregado', ascending=False))
ciudad_no['Total'] = ciudad_no['No entregado']

# Detalle no entregados
det_no = (tab[tab['Entregado'] == 'No entregado']
           [['Entregado','ot','ciudad','xca_cause']]
           .head(20))

# Por dia - ultimo mes disponible
max_mes = tab['mes '].max()
last_mes = tab[tab['mes '] == max_mes].copy()
dia_df = (last_mes.groupby(['dia_fin', 'Entregado'])['ot']
          .count()
          .unstack(fill_value=0)
          .reset_index()
          .rename(columns={'dia_fin':'DIA'}))
for col in ['Entregado', 'No entregado']:
    if col not in dia_df.columns:
        dia_df[col] = 0
dia_df = dia_df.sort_values('DIA').dropna(subset=['DIA'])
dia_df['DIA'] = dia_df['DIA'].astype(int)

# ── Abrir workbook y crear/limpiar hoja Resumen ──────────────────────────────
print("Escribiendo hoja Resumen...")
wb = load_workbook(EXCEL_FILE)

if SHEET_OUT in wb.sheetnames:
    del wb[SHEET_OUT]
ws = wb.create_sheet(SHEET_OUT, 0)

# ── TITULO ───────────────────────────────────────────────────────────────────
ws.merge_cells('A1:P1')
tc = ws['A1']
tc.value = f'SEGUIMIENTO REPORTES TECNICOS  R3  — {ALIADO_FILTRO} / {APLICA_FILTRO}'
tc.font = Font(bold=True, size=16, color=COLOR_BLANCO, name='Calibri')
tc.fill = PatternFill('solid', fgColor=COLOR_HEADER)
tc.alignment = Alignment(horizontal='center', vertical='center')
ws.row_dimensions[1].height = 32

# ── TABLA 1: Resumen Aliado ──────────────────────────────────────────────────
# Fila 3-9, columnas A-C
R = 3
header_cell(ws, R, 1, 'ALIADO', bg=COLOR_ROJO)
header_cell(ws, R, 2, 'OT', bg=COLOR_ROJO)
header_cell(ws, R, 3, '%', bg=COLOR_ROJO)

data_cell(ws, R+1, 1, f'☐ {ALIADO_FILTRO}', bold=True)
data_cell(ws, R+1, 2, total, bold=True, num_fmt='#,##0')
data_cell(ws, R+1, 3, 1.0, bold=True, num_fmt='0.00%')

rows_aliado = [
    ('Entregado',              ent,   pct_ent,  COLOR_VERDE2),
    ('No entregado',           no_ent, pct_no,  COLOR_ROJO),
    ('Error cierre de aliado', err,   pct_err,  COLOR_AMARILLO),
]
for i, (lbl, val, pct, clr) in enumerate(rows_aliado):
    data_cell(ws, R+2+i, 1, f'   {lbl}', align='left', fg='FF000000')
    data_cell(ws, R+2+i, 2, val, num_fmt='#,##0')
    data_cell(ws, R+2+i, 3, pct, num_fmt='0.00%')

data_cell(ws, R+5, 1, 'Total', bold=True)
data_cell(ws, R+5, 2, total, bold=True, num_fmt='#,##0')
data_cell(ws, R+5, 3, 1.0, bold=True, num_fmt='0.00%')

# ── TABLA 2: Causa de Falla ──────────────────────────────────────────────────
R = 3
C = 5
header_cell(ws, R, C, 'CAUSA DE FALLA', bg=COLOR_ROJO)
header_cell(ws, R, C+1, 'OT', bg=COLOR_ROJO)
header_cell(ws, R, C+2, '%', bg=COLOR_ROJO)

for i, row in causa_df.iterrows():
    r = R + 1 + list(causa_df.index).index(i)
    data_cell(ws, r, C, row['xca_cause'], align='left')
    data_cell(ws, r, C+1, int(row['OT']), num_fmt='#,##0')
    data_cell(ws, r, C+2, row['%'], num_fmt='0.00%')

# Total
last_r = R + 1 + len(causa_df)
data_cell(ws, last_r, C, 'Total', bold=True)
data_cell(ws, last_r, C+1, total, bold=True, num_fmt='#,##0')
data_cell(ws, last_r, C+2, 1.0, bold=True, num_fmt='0.00%')

# ── TABLA 3: Ciudad - No entregados ──────────────────────────────────────────
R = 3
C = 9
header_cell(ws, R, C, 'CIUDAD', bg=COLOR_ROJO)
header_cell(ws, R, C+1, 'No entregado', bg=COLOR_ROJO)
header_cell(ws, R, C+2, 'Total', bg=COLOR_ROJO)

for i, (_, row) in enumerate(ciudad_no.iterrows()):
    data_cell(ws, R+1+i, C, row['ciudad'])
    data_cell(ws, R+1+i, C+1, int(row['No entregado']))
    data_cell(ws, R+1+i, C+2, int(row['Total']))

total_no = ciudad_no['No entregado'].sum()
data_cell(ws, R+1+len(ciudad_no), C, 'Total', bold=True)
data_cell(ws, R+1+len(ciudad_no), C+1, int(total_no), bold=True)
data_cell(ws, R+1+len(ciudad_no), C+2, int(total_no), bold=True)

# ── TABLA 4: Detalle No entregados ───────────────────────────────────────────
R = 3
C = 13
header_cell(ws, R, C,   'Entregado',  bg=COLOR_ROJO)
header_cell(ws, R, C+1, 'OT',         bg=COLOR_ROJO)
header_cell(ws, R, C+2, 'Ciudad',     bg=COLOR_ROJO)
header_cell(ws, R, C+3, 'xca_cause',  bg=COLOR_ROJO)

for i, (_, row) in enumerate(det_no.iterrows()):
    data_cell(ws, R+1+i, C,   str(row['Entregado']), align='left')
    data_cell(ws, R+1+i, C+1, str(row['ot']))
    data_cell(ws, R+1+i, C+2, str(row['ciudad']))
    data_cell(ws, R+1+i, C+3, str(row['xca_cause']), align='left')

# ── TABLA 5 (datos grafica por mes) ─────────────────────────────────────────
# Escribir datos auxiliares para la grafica - fila 25+
GR_ROW = 26  # fila inicio datos grafica mes
GR_COL = 1

ws.cell(row=GR_ROW-1, column=GR_COL, value='(datos grafica por mes)')
ws.cell(row=GR_ROW-1, column=GR_COL).font = Font(italic=True, color='FF888888', size=8)

ws.cell(row=GR_ROW, column=GR_COL, value='MES')
ws.cell(row=GR_ROW, column=GR_COL+1, value='Entregado')
ws.cell(row=GR_ROW, column=GR_COL+2, value='Error cierre de aliado')
ws.cell(row=GR_ROW, column=GR_COL+3, value='No entregado')
ws.cell(row=GR_ROW, column=GR_COL+4, value='Total')

for j, (_, row) in enumerate(mes_df.iterrows()):
    r = GR_ROW + 1 + j
    ws.cell(row=r, column=GR_COL,   value=int(row['MES']))
    ws.cell(row=r, column=GR_COL+1, value=int(row.get('Entregado', 0)))
    ws.cell(row=r, column=GR_COL+2, value=int(row.get('Error cierre de aliado', 0)))
    ws.cell(row=r, column=GR_COL+3, value=int(row.get('No entregado', 0)))
    ws.cell(row=r, column=GR_COL+4, value=int(row['Total']))

n_mes = len(mes_df)

# ── TABLA 6 (datos grafica por dia) ─────────────────────────────────────────
GD_ROW = GR_ROW
GD_COL = 7

ws.cell(row=GD_ROW-1, column=GD_COL, value='(datos grafica por dia)')
ws.cell(row=GD_ROW-1, column=GD_COL).font = Font(italic=True, color='FF888888', size=8)

ws.cell(row=GD_ROW, column=GD_COL,   value='DIA')
ws.cell(row=GD_ROW, column=GD_COL+1, value='Entregado')
ws.cell(row=GD_ROW, column=GD_COL+2, value='No entregado')

for j, (_, row) in enumerate(dia_df.iterrows()):
    r = GD_ROW + 1 + j
    ws.cell(row=r, column=GD_COL,   value=int(row['DIA']))
    ws.cell(row=r, column=GD_COL+1, value=int(row.get('Entregado', 0)))
    ws.cell(row=r, column=GD_COL+2, value=int(row.get('No entregado', 0)))

n_dia = len(dia_df)

# ── GRAFICA POR MES ───────────────────────────────────────────────────────────
chart_mes = BarChart()
chart_mes.type = 'col'
chart_mes.grouping = 'stacked'
chart_mes.overlap = 100
chart_mes.title = None
chart_mes.y_axis.title = 'OT'
chart_mes.x_axis.title = 'MES'
chart_mes.style = 10
chart_mes.width = 18
chart_mes.height = 12

# Categorias (mes)
cats_mes = Reference(ws, min_col=GR_COL, min_row=GR_ROW+1, max_row=GR_ROW+n_mes)
chart_mes.set_categories(cats_mes)

# Series
s_labels_mes = ['Entregado', 'Error cierre de aliado', 'No entregado']
s_colors_mes  = [COLOR_VERDE_GRAFICAS, 'FFFFC000', COLOR_ROJO_GRAFICAS]
for idx, (lbl, clr) in enumerate(zip(s_labels_mes, s_colors_mes)):
    col_idx = GR_COL + 1 + idx
    data_ref = Reference(ws, min_col=col_idx, min_row=GR_ROW, max_row=GR_ROW+n_mes)
    from openpyxl.chart import Series
    series = Series(data_ref, title_from_data=True)
    series.graphicalProperties.solidFill = clr
    series.graphicalProperties.line.solidFill = clr
    # Mostrar total en la barra (solo entregado para imitar PBI)
    if lbl == 'Entregado':
        series.dLbls = DataLabelList()
        series.dLbls.showVal = True
        series.dLbls.showLegendKey = False
        series.dLbls.showCatName = False
        series.dLbls.showSerName = False
    chart_mes.append(series)

ws.add_chart(chart_mes, 'A14')

# ── GRAFICA POR DIA ───────────────────────────────────────────────────────────
chart_dia = BarChart()
chart_dia.type = 'col'
chart_dia.grouping = 'clustered'
chart_dia.title = None
chart_dia.y_axis.title = 'OT'
chart_dia.x_axis.title = 'Dia fin del mantenimiento'
chart_dia.style = 10
chart_dia.width = 18
chart_dia.height = 12

cats_dia = Reference(ws, min_col=GD_COL, min_row=GD_ROW+1, max_row=GD_ROW+n_dia)
chart_dia.set_categories(cats_dia)

s_labels_dia = ['Entregado', 'No entregado']
s_colors_dia  = [COLOR_VERDE_GRAFICAS, COLOR_ROJO_GRAFICAS]
for idx, (lbl, clr) in enumerate(zip(s_labels_dia, s_colors_dia)):
    col_idx = GD_COL + 1 + idx
    data_ref = Reference(ws, min_col=col_idx, min_row=GD_ROW, max_row=GD_ROW+n_dia)
    from openpyxl.chart import Series
    series = Series(data_ref, title_from_data=True)
    series.graphicalProperties.solidFill = clr
    series.graphicalProperties.line.solidFill = clr
    series.dLbls = DataLabelList()
    series.dLbls.showVal = True
    series.dLbls.showLegendKey = False
    series.dLbls.showCatName = False
    series.dLbls.showSerName = False
    chart_dia.append(series)

ws.add_chart(chart_dia, 'I14')

# ── Anchos de columna ─────────────────────────────────────────────────────────
col_widths = {
    1: 22, 2: 8, 3: 8,          # Tabla aliado
    4: 2,                         # Separador
    5: 32, 6: 8, 7: 8,           # Causa de falla
    8: 2,                         # Separador
    9: 14, 10: 14, 11: 8,        # Ciudad
    12: 2,                        # Separador
    13: 16, 14: 14, 15: 12, 16: 28,  # Detalle
}
for col, width in col_widths.items():
    ws.column_dimensions[get_column_letter(col)].width = width

ws.row_dimensions[1].height = 35
for r in range(2, 25):
    ws.row_dimensions[r].height = 15

# Ocultar las filas de datos auxiliares de graficas
for r in range(GR_ROW-1, GR_ROW+max(n_mes, n_dia)+5):
    ws.row_dimensions[r].hidden = False  # visible para que las graficas lean bien

# Freeze top row + titulo
ws.freeze_panes = 'A3'

print("Guardando archivo...")
wb.save(EXCEL_FILE)
print(f"\n✅ Listo. Hoja '{SHEET_OUT}' generada en:\n   {EXCEL_FILE}")
print(f"\nResumen de datos (filtro: {ALIADO_FILTRO} / {APLICA_FILTRO}):")
print(f"  Total OTs : {total:,}")
print(f"  Entregado : {ent:,}  ({pct_ent:.1%})")
print(f"  No entregado : {no_ent}")
print(f"  Error cierre : {err}")
print(f"  Meses con datos: {sorted(mes_df['MES'].tolist())}")
print(f"  Ultimo mes (grafica por dia): {int(max_mes)}")