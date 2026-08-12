
import pandas as pd
from sqlalchemy import create_engine
import traceback

# --- Configuración de la conexión a la base de datos

# usuario_mysql = "root"
# pass_mysql = ""
# host_mysql = "127.0.0.1"
# puerto_mysql = "3306"
# db_mysql = "ccot"

#-------------------------------------------
usuario_mysql = "ccot"
pass_mysql = "ccot"
host_mysql = "10.108.34.32"
puerto_mysql = "33063"
db_mysql = "ccot"

#-------------------------------------------------------------
# Motor de conexión a base de datos
engine = create_engine(f"mysql+pymysql://{usuario_mysql}:{pass_mysql}@{host_mysql}:{puerto_mysql}/{db_mysql}")

def subir_datos_desde_excel(engine, ruta_excel):
    try:
        # Leer el archivo Excel
        df = pd.read_excel(ruta_excel)

        # Agregar la columna 'Fecha_carga' con la fecha y hora actual
        df['Fecha_carga'] = pd.Timestamp.now()

        # Asegurarse de que las columnas tengan el tipo de datos correcto
        df = df.astype({
            'Orden de trabajo': 'str',
            'Descripción': 'str',
            'Prioridad': 'str',
            'Articulo de configuración': 'str',
            'Ubicación': 'str',
            'Regional': 'str',
            'Departamento': 'str',
            'Ciudad / Municipio': 'str',
            'Aliado': 'str',
            'OT WFM': 'str',
            'Tipo de trabajo': 'str',
            'Estado': 'str',
            'Descripcion estado': 'str',
            'Completado por contratista': 'str',
            'Incidente relacionado': 'str',
            'Estado Incidente': 'str',
            'Clasificación': 'str',
            'Ruta de clasificación': 'str',
            'Propietario': 'str',
            'Grupo Site Owner': 'str',
            'Descripción grupo': 'str',
            'SMU': 'str',
            'Fecha de creación': 'str',
            'Inicio real': 'str',
            'Finalización real': 'str',
            'Inicio programado': 'str',
            'Finalización programada': 'str',
            'Fecha_carga': 'datetime64[ns]'
        })

        # Subir los datos a la tabla 'espejo'
        df.to_sql('espejo', con=engine, if_exists='append', index=False)
        print("Datos subidos correctamente a la tabla 'espejo'.")
    except Exception as e:
        print(f"Error al subir los datos a la tabla 'espejo': {e}")
        print(traceback.format_exc())

# Ruta al archivo Excel en el escritorio
ruta_excel = r"D:\OneDrive - Comunicacion Celular S.A.- Comcel S.A\Escritorio\AutsAndres\SIMPLE\OTs\incidentes.xlsx"
# Llamar a la función para subir los datos desde el archivo Excel
subir_datos_desde_excel(engine, ruta_excel)



