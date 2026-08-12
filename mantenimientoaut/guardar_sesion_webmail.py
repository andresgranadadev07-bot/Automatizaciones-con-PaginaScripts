"""
guardar_sesion_webmail.py
Redirige al script central de renovacion de sesion en aut-afectacion.
La sesion es compartida por todos los scripts de envio de correo.

USO: python guardar_sesion_webmail.py
"""
import subprocess, sys
from pathlib import Path

script_central = Path(__file__).parent.parent / "aut-afectacion" / "guardar_sesion_webmail.py"
print(f"Ejecutando script central: {script_central}")
resultado = subprocess.run([sys.executable, str(script_central)])
sys.exit(resultado.returncode)
