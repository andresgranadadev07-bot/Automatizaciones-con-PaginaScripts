import pandas as pd
from datetime import datetime
import os
import xlwings as xw

# ==========================================
# 1. CARGA DE ARCHIVOS Y CONFIGURACIÓN INICIAL
# ==========================================
ruta_main = 'Base TRF ZONAS41.xlsx'
ruta_mes = 'base_mes_actual.xlsx'

print("⏳ 1/6 Cargando bases de datos (esto puede tardar unos segundos)...")
# Especificamos explícitamente que solo lea la pestaña 'Base'
df_main = pd.read_excel(ruta_main, sheet_name='Base')
df_mes = pd.read_excel(ruta_mes)

# ==========================================
# 2. DETECCIÓN DINÁMICA Y VALIDACIÓN DEL MES
# ==========================================
print("⏳ 2/6 Detectando el mes a procesar...")
df_mes['fecha'] = pd.to_datetime(df_mes['fecha'], errors='coerce').dt.strftime('%Y-%m')
meses_detectados = df_mes['fecha'].dropna().unique()

if len(meses_detectados) != 1:
    raise ValueError(f"🚨 ERROR: El archivo de tu compañero tiene múltiples meses mezclados o fechas inválidas. Meses detectados: {meses_detectados}")

periodo_actual = meses_detectados[0]
print(f"✅ Mes detectado correctamente: {periodo_actual}")

# ==========================================
# 3. LIMPIEZA DE LA BASE MAIN
# ==========================================
print("⏳ 3/6 Limpiando el mes actual en la base principal...")
df_main['fecha'] = pd.to_datetime(df_main['fecha'], errors='coerce').dt.strftime('%Y-%m')
df_main = df_main[df_main['fecha'] != periodo_actual]

# ==========================================
# 4. ADAPTACIÓN DE LA BASE MES ACTUAL
# ==========================================
print("⏳ 4/6 Adaptando columnas y extrayendo fechas...")
df_mes.rename(columns={'ciudad': 'ciudad1', 'regional': 'Regional'}, inplace=True)
df_mes['Distrito'] = pd.NA
df_mes['Opera'] = pd.NA
df_mes['fecha_fin_afectacion'] = pd.to_datetime(df_mes['fecha_fin_afectacion'], errors='coerce')
df_mes['fecha_fin_afec'] = df_mes['fecha_fin_afectacion'].dt.date

# ==========================================
# 5. APLICACIÓN DE REGLAS (DICCIONARIOS)
# ==========================================
print("⏳ 5/6 Aplicando reglas de Jefes y Localidades...")
mapa_condiciones = {
    ("CALI", "CONECTAR"): "VICTORIA MAZUERA EDWIN ANDERSON",
    ("YUMBO", "CONECTAR"): "VICTORIA MAZUERA EDWIN ANDERSON",
    ("CALI", "TABASCO"): "ANGULO PEÑALOZA FERNANDO",
    ("JAMUNDI", "TABASCO"): "ANGULO PEÑALOZA FERNANDO",
    ("PALMIRA", "CONECTAR"): "IBAÑEZ PAREDES SANTIAGO",
    ("GUADALAJARA DE BUGA", "CONECTAR"): "IBAÑEZ PAREDES SANTIAGO",
    ("TULUA", "CONECTAR"): "IBAÑEZ PAREDES SANTIAGO",
    ("CERRITO", "CONECTAR"): "IBAÑEZ PAREDES SANTIAGO",
    ("FLORIDA", "CONECTAR"): "IBAÑEZ PAREDES SANTIAGO",
    ("PRADERA", "CONECTAR"): "IBAÑEZ PAREDES SANTIAGO",
    ("CANDELARIA", "CONECTAR"): "IBAÑEZ PAREDES SANTIAGO",
    ("BUENAVENTURA", "CONECTAR"): "IBAÑEZ PAREDES SANTIAGO",
    ("CIUDAD DEL CAMPO", "CONECTAR"): "IBAÑEZ PAREDES SANTIAGO",
    ("IBAGUE", "CONECTAR"): "GAMBOA VASQUEZ ALEX BLADIMIR",
    ("GIRARDOT", "CONECTAR"): "GAMBOA VASQUEZ ALEX BLADIMIR",
    ("ESPINAL", "CONECTAR"): "GAMBOA VASQUEZ ALEX BLADIMIR",
    ("NEIVA", "TABASCO"): "DIAZ CAVIEDES YHONN FELIPE",
    ("FLORENCIA", "CONECTAR"): "DIAZ CAVIEDES YHONN FELIPE",
    ("POPAYAN", "TABASCO"): "FERNANDEZ TOVAR AUGUSTO ANTONIO",
    ("SANTANDER DE QUILICHAO", "TABASCO"): "FERNANDEZ TOVAR AUGUSTO ANTONIO",
    ("PASTO", "TABASCO"): "FERNANDEZ TOVAR AUGUSTO ANTONIO",
    ("IPIALES", "TABASCO"): "FERNANDEZ TOVAR AUGUSTO ANTONIO",
    ("CARTAGO", "CONECTAR"): "IBAÑEZ PAREDES SANTIAGO",
    ("PITALITO", "TABASCO"): "DIAZ CAVIEDES YHONN FELIPE",
    ("CARTAGENA DEL CHAIRA", "CONECTAR"): "DIAZ CAVIEDES YHONN FELIPE",
    ("MELGAR", "CONECTAR"): "GAMBOA VASQUEZ ALEX BLADIMIR",
    ("GARZON", "TABASCO"): "DIAZ CAVIEDES YHONN FELIPE",
    ("VILLA RICA", "TABASCO"): "FERNANDEZ TOVAR AUGUSTO ANTONIO",
    ("ZARZAL", "CONECTAR"): "IBAÑEZ PAREDES SANTIAGO",
    ("GUAMO", "CONECTAR"): "GAMBOA VASQUEZ ALEX BLADIMIR",
    ("ANDALUCIA", "CONECTAR"): "IBAÑEZ PAREDES SANTIAGO",
    ("FLANDES", "CONECTAR"): "GAMBOA VASQUEZ ALEX BLADIMIR",
    ("EL PAUJIL", "CONECTAR"): "DIAZ CAVIEDES YHONN FELIPE",
    ("PUERTO TEJADA", "TABASCO"): "FERNANDEZ TOVAR AUGUSTO ANTONIO",
    ("SEVILLA", "CONECTAR"): "IBAÑEZ PAREDES SANTIAGO",
    ("LA PLATA", "TABASCO"): "DIAZ CAVIEDES YHONN FELIPE",
    ("ALTAMIRA", "TABASCO"): "DIAZ CAVIEDES YHONN FELIPE",
    ("RIOFRIO", "CONECTAR"): "IBAÑEZ PAREDES SANTIAGO",
    ("PATIA (EL BORDO)", "TABASCO"): "FERNANDEZ TOVAR AUGUSTO ANTONIO",
    ("HONDA", "CONECTAR"): "GAMBOA VASQUEZ ALEX BLADIMIR",
    ("PUERTO ASIS", "TABASCO"): "GAMBOA VASQUEZ ALEX BLADIMIR",
    ("ROLDANILLO", "CONECTAR"): "IBAÑEZ PAREDES SANTIAGO",
    ("MOCOA", "TABASCO"): "GAMBOA VASQUEZ ALEX BLADIMIR",
    ("MARIQUITA", "CONECTAR"): "GAMBOA VASQUEZ ALEX BLADIMIR",
    ("GUADUAS", "CONECTAR"): "GAMBOA VASQUEZ ALEX BLADIMIR",
    ("LA UNION - VALLE DEL CAUCA", "CONECTAR"): "IBAÑEZ PAREDES SANTIAGO",
    ("BUGALAGRANDE", "CONECTAR"): "IBAÑEZ PAREDES SANTIAGO",
    ("TOTORO", "TABASCO"): "FERNANDEZ TOVAR AUGUSTO ANTONIO",
    ("CAMPOALEGRE", "TABASCO"): "DIAZ CAVIEDES YHONN FELIPE",
    ("CAICEDONIA", "CONECTAR"): "IBAÑEZ PAREDES SANTIAGO",
    ("PRADO", "CONECTAR"): "DIAZ CAVIEDES YHONN FELIPE",
    ("CHAPARRAL", "CONECTAR"): "DIAZ CAVIEDES YHONN FELIPE"
}

def asignar_localidad(row):
    ciudad = str(row['ciudad1']).strip().upper()
    aliado = str(row['aliado']).strip().upper()
    return mapa_condiciones.get((ciudad, aliado), 0)

def asignar_jefe_zonificado(row):
    ciudad = str(row['ciudad1']).strip().upper()
    aliado = str(row['aliado']).strip().upper()
    excluidos_jefe = ["CALI", "YUMBO", "JAMUNDI", "PALMIRA", "GUADALAJARA DE BUGA", 
                      "TULUA", "CERRITO", "FLORIDA", "PRADERA"]
    if ciudad in excluidos_jefe:
        return 0
    return mapa_condiciones.get((ciudad, aliado), 0)

df_mes['LOCALIDAD'] = df_mes.apply(asignar_localidad, axis=1)
df_mes['Jefe Zonificado'] = df_mes.apply(asignar_jefe_zonificado, axis=1)

# ==========================================
# 6. UNIÓN, EXPORTACIÓN Y RESPALDO (VÍA XLWINGS)
# ==========================================
print("⏳ 6/6 Concatenando y preparando datos finales...")
columnas_orden = df_main.columns.tolist()
df_mes = df_mes.reindex(columns=columnas_orden)
df_final = pd.concat([df_main, df_mes], ignore_index=True)

print("🚀 Escribiendo en Excel de forma ultra rápida con xlwings...")
# Asegurar que el archivo exista antes de intentar abrirlo
if not os.path.exists(ruta_main):
    raise FileNotFoundError(f"No se encontró el archivo {ruta_main}")

# Iniciar Excel de forma invisible
app = xw.App(visible=False)
try:
    # Desactivar la actualización de pantalla y cálculos automáticos para máxima velocidad
    app.screen_updating = False
    app.calculation = 'manual'
    
    # Abrir el libro de Excel
    wb = app.books.open(ruta_main)
    sheet = wb.sheets['Base']
    
    # Limpiar el contenido actual de la hoja (excepto encabezados si lo deseas, 
    # pero al sobrescribir desde A1 con el DataFrame completo es más seguro limpiar todo)
    sheet.clear_contents()
    
    # Pegar todo el DataFrame desde la celda A1 (sin incluir el índice numérico)
    sheet.range('A1').options(index=False).value = df_final
    
    # Guardar y cerrar
    wb.save()
    print(f"✅ ¡Actualización exitosa! La pestaña 'Base' en '{ruta_main}' ha sido actualizada al instante.")
finally:
    # Asegurarnos de que Excel se cierre correctamente incluso si hay un error
    wb.close()
    app.quit()

# 6.2 Renombrar el archivo del compañero
nuevo_nombre_mes = f"base_mes_{periodo_actual}.xlsx"
if os.path.exists(nuevo_nombre_mes):
    os.remove(nuevo_nombre_mes)

os.rename(ruta_mes, nuevo_nombre_mes)
print(f"📦 Archivo mensual archivado correctamente como: '{nuevo_nombre_mes}'")