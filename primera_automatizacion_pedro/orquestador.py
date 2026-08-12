import subprocess
import sys

def ejecutar_script(nombre_script):
    print(f"\n--- Iniciando {nombre_script} ---")
    # sys.executable asegura que se use el mismo entorno de Python 3.12
    resultado = subprocess.run([sys.executable, nombre_script])
    
    # Validar si el script falló (returncode distinto de 0)
    if resultado.returncode != 0:
        print(f"❌ Error detectado al ejecutar {nombre_script}. Deteniendo el orquestador por seguridad.")
        sys.exit(1)
        
    print(f"✅ {nombre_script} finalizado correctamente.")

if __name__ == "__main__":
    print("🚀 Iniciando Orquestador de Actualización de Base...")
    
    # Paso 1: Ejecutar el script que genera base_mes_actual.xlsx
    ejecutar_script("script_mes_actual.py")
    
    # Paso 2: Ejecutar tu script que actualiza base_main.xlsx
    ejecutar_script("script_base_principal.py")
    
    print("\n🎉 Automatizacion de actualización finalizado exitosamente.")