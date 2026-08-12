import win32com.client

excel = win32com.client.Dispatch("Excel.Application")
excel.Visible = True

wb = excel.Workbooks.Open(r"C:\Users\38518871\Downloads\Base TRF ZONAS41.xlsx")
ws = wb.Sheets("Resumen TRF Gnral y por Jefes")

for chart in ws.ChartObjects():
    print("Nombre:", chart.Name)
    print("Título:", chart.Chart.ChartTitle.Text if chart.Chart.HasTitle else "Sin título")
    print("-" * 40)