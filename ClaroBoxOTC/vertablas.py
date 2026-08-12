import mysql.connector
from datetime import date, timedelta

DB_CONFIG = {
    "host": "10.108.34.32",
    "port": 33063,
    "user": "ccot",
    "password": "ccot",
    "database": "ccot",
    "charset": "utf8mb4",
}

try:
    conn = mysql.connector.connect(**DB_CONFIG)
    cursor = conn.cursor()
    
    # Consulta 1: Ver si hay ALGÚN dato en la tabla
    print("=== CONSULTA 1: Cualquier registro (sin filtros) ===\n")
    cursor.execute("SELECT COUNT(*) as total FROM wf_futuro")
    total = cursor.fetchone()[0]
    print(f"Total de registros en la tabla: {total}\n")
    
    # Consulta 2: Ver registros con Origen = 'REGION OCCIDENTE'
    print("=== CONSULTA 2: Con Origen = 'REGION OCCIDENTE' ===\n")
    cursor.execute("SELECT COUNT(*) as total FROM wf_futuro WHERE Origen = 'REGION OCCIDENTE'")
    total_occ = cursor.fetchone()[0]
    print(f"Registros con Origen='REGION OCCIDENTE': {total_occ}\n")
    
    # Consulta 3: Ver fechas disponibles
    print("=== CONSULTA 3: Fechas disponibles ===\n")
    cursor.execute("SELECT DISTINCT DATE(Fecha) as fecha FROM wf_futuro WHERE Origen = 'REGION OCCIDENTE' ORDER BY fecha DESC LIMIT 10")
    print("Últimas 10 fechas con datos:")
    for row in cursor.fetchall():
        print(f"  {row[0]}")
    
    # Consulta 4: Tu consulta exacta
    print("\n=== CONSULTA 4: Tu consulta exacta ===\n")
    hoy = date.today()
    manana = hoy + timedelta(days=1)
    cursor.execute("""
        SELECT COUNT(*) as total
        FROM wf_futuro 
        WHERE Origen = 'REGION OCCIDENTE' 
          AND Fecha >= %s 
          AND `INSTALACION ANDROID TV` = 'si' 
          AND Fecha < DATE_ADD(%s, INTERVAL 2 DAY)
    """, (hoy, hoy))
    total_final = cursor.fetchone()[0]
    print(f"Registros con tus filtros: {total_final}")
    print(f"Fecha usada: {hoy} a {manana}")
    
    cursor.close()
    conn.close()
    
except Exception as e:
    print(f"Error: {e}")