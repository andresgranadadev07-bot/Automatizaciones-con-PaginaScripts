"""
scheduler.py
────────────────────────────────────────────────────────────
Ejecuta verificar_cierres.py de lunes a viernes a las 06:30.
NO requiere permisos de administrador.

Uso:
    python scheduler.py

Déjalo corriendo en una terminal de VS Code (minimizada está bien).
Si reinicias el PC, vuelve a correrlo.
────────────────────────────────────────────────────────────
"""

import subprocess
import sys
import os
import time
import datetime
import logging

# ─────────────────────────────────────────────────────────
# CONFIGURACIÓN
# ─────────────────────────────────────────────────────────
HORA_EJECUCION = "06:30"   # hora de disparo L-V

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
SCRIPT_PY  = os.path.join(SCRIPT_DIR, "verificar_cierres.py")
LOG_DIR    = os.path.join(SCRIPT_DIR, "logs")
os.makedirs(LOG_DIR, exist_ok=True)

LOG_SCHEDULER = os.path.join(LOG_DIR, "scheduler.log")

# ─────────────────────────────────────────────────────────
# LOGGING del scheduler (separado del log de verificación)
# ─────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | SCHEDULER | %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
    handlers=[
        logging.FileHandler(LOG_SCHEDULER, encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ]
)
log = logging.getLogger(__name__)


# ─────────────────────────────────────────────────────────
# LÓGICA PRINCIPAL
# ─────────────────────────────────────────────────────────
def es_dia_laboral() -> bool:
    """Lunes=0 … Viernes=4"""
    return datetime.datetime.now().weekday() < 5


def segundos_hasta(hora_str: str) -> float:
    """
    Calcula cuántos segundos faltan para la próxima ocurrencia de hora_str (HH:MM).
    Si ya pasó hoy, apunta al día siguiente.
    """
    ahora = datetime.datetime.now()
    h, m  = map(int, hora_str.split(":"))
    objetivo = ahora.replace(hour=h, minute=m, second=0, microsecond=0)
    if objetivo <= ahora:
        objetivo += datetime.timedelta(days=1)
    return (objetivo - ahora).total_seconds()


def ejecutar_verificacion():
    """Lanza verificar_cierres.py como subproceso y loguea el resultado."""
    if not es_dia_laboral():
        log.info("Hoy no es día laboral — omitiendo ejecución.")
        return

    log.info(f"▶ Lanzando: {SCRIPT_PY}")
    try:
        resultado = subprocess.run(
            [sys.executable, SCRIPT_PY],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
        )
        if resultado.returncode == 0:
            log.info("✅ verificar_cierres.py finalizó correctamente.")
        else:
            log.error(f"❌ verificar_cierres.py terminó con error (código {resultado.returncode}).")
            if resultado.stderr:
                log.error(f"   stderr: {resultado.stderr[:500]}")
    except Exception as e:
        log.error(f"❌ No se pudo ejecutar el script: {e}")


def calcular_proxima(hora_str: str) -> datetime.datetime:
    ahora = datetime.datetime.now()
    h, m  = map(int, hora_str.split(":"))
    objetivo = ahora.replace(hour=h, minute=m, second=0, microsecond=0)
    if objetivo <= ahora:
        objetivo += datetime.timedelta(days=1)
    return objetivo


# ─────────────────────────────────────────────────────────
# BUCLE PRINCIPAL — sin librerías externas
# ─────────────────────────────────────────────────────────
def main():
    log.info("=" * 55)
    log.info("  SCHEDULER DE VERIFICACIÓN DE CIERRES")
    log.info(f"  Disparo: Lunes a Viernes a las {HORA_EJECUCION}")
    log.info(f"  Script:  {SCRIPT_PY}")
    log.info("=" * 55)

    if not os.path.isfile(SCRIPT_PY):
        log.error(f"No se encontró el script: {SCRIPT_PY}")
        log.error("Asegúrate de que scheduler.py y verificar_cierres.py estén en la misma carpeta.")
        sys.exit(1)

    ya_ejecutado_hoy  = None  # guarda la fecha en que ya corrió
    ultimo_log_espera = None  # guarda la hora (HH) del último log de "en espera"

    # Ventana de disparo: hasta 10 minutos después de HORA_EJECUCION.
    # Protege contra suspensiones del PC donde el sleep se "congela"
    # y el proceso se reactiva ya pasado el minuto exacto.
    H_OBJ, M_OBJ = map(int, HORA_EJECUCION.split(":"))
    VENTANA_MIN = 10  # minutos de margen hacia adelante

    def dentro_de_ventana(ahora: datetime.datetime) -> bool:
        objetivo = ahora.replace(hour=H_OBJ, minute=M_OBJ, second=0, microsecond=0)
        diff = (ahora - objetivo).total_seconds()
        return 0 <= diff <= VENTANA_MIN * 60  # entre 06:30:00 y 06:39:59

    while True:
        ahora = datetime.datetime.now()
        hoy   = ahora.date()

        # ¿Estamos dentro de la ventana de disparo y no ha corrido hoy?
        if dentro_de_ventana(ahora) and ya_ejecutado_hoy != hoy:
            ya_ejecutado_hoy  = hoy
            ultimo_log_espera = None
            ejecutar_verificacion()
            # Duerme 15 min para salir bien de la ventana y no re-disparar
            time.sleep(900)
            continue

        # Loguear "en espera" solo una vez por hora (cuando cambia la hora exacta)
        hora_actual_h = ahora.hour
        if ultimo_log_espera != hora_actual_h:
            ultimo_log_espera = hora_actual_h
            proxima = calcular_proxima(HORA_EJECUCION)
            faltan  = proxima - ahora
            horas   = int(faltan.total_seconds() // 3600)
            minutos = int((faltan.total_seconds() % 3600) // 60)
            log.info(f"En espera — próxima ejecución: {proxima.strftime('%d/%m/%Y %H:%M')} "
                     f"(faltan {horas}h {minutos}m)")

        # Duerme 30 segundos para no perderse el minuto de disparo
        time.sleep(30)


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        log.info("\n⏹ Scheduler detenido manualmente (Ctrl+C).")