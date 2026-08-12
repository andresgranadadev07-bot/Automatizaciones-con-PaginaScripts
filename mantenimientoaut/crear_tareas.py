"""
crear_tareas.py
Mantiene corriendo la automatización en segundo plano.
Ejecuta backlog.py a las 7:00, 11:00, 14:00 y 17:00 — todos los días.

USO:
    python crear_tareas.py          → corre con ventana visible
    pythonw crear_tareas.py         → corre sin ventana (background)

Detener: Ctrl+C en la terminal, o cierra el proceso desde el Administrador
de tareas (pythonw.exe).
"""

import subprocess
import sys
import logging
import time
from pathlib import Path
from datetime import datetime

import schedule

# ── Configuración ──────────────────────────────────────────────────────────────
BASE_DIR  = Path(__file__).parent
SCRIPT    = BASE_DIR / "backlog.py"
LOG_FILE  = BASE_DIR / "scheduler.log"
PYTHON    = sys.executable

HORARIOS  = ["07:00", "11:00", "14:00", "17:00"]

# ── Logger ─────────────────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%d/%m/%Y %H:%M:%S",
    handlers=[
        logging.FileHandler(LOG_FILE, encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ],
)
log = logging.getLogger(__name__)


# ── Ejecución del script principal ─────────────────────────────────────────────
def run_automation():
    ahora = datetime.now()
    log.info("─" * 60)
    log.info("▶  Disparando automatización — %s", ahora.strftime("%A %d/%m/%Y %H:%M"))
    log.info("─" * 60)

    if not SCRIPT.exists():
        log.error("No se encontró el script: %s", SCRIPT)
        log.error("Asegúrate de que backlog.py está en la misma carpeta.")
        return

    try:
        result = subprocess.run(
            [PYTHON, str(SCRIPT)],
            cwd=str(BASE_DIR),
            capture_output=False,   # muestra output en la misma terminal
            text=True,
        )
        if result.returncode == 0:
            log.info("✅  Automatización finalizada correctamente.")
        else:
            log.error("❌  Automatización terminó con código de error: %s", result.returncode)
    except Exception as e:
        log.exception("❌  Error al lanzar el script: %s", e)

    # Mostrar cuándo es el próximo disparo
    prox = schedule.next_run()
    if prox:
        log.info("⏭  Próxima ejecución programada: %s", prox.strftime("%A %d/%m/%Y %H:%M"))
    log.info("─" * 60)


# ── Registrar horarios ─────────────────────────────────────────────────────────
def registrar_horarios():
    schedule.clear()
    for hora in HORARIOS:
        schedule.every().day.at(hora).do(run_automation)
    log.info("Horarios registrados: %s", " | ".join(HORARIOS))


# ── Loop principal con tolerancia a errores ────────────────────────────────────
def main():
    log.info("=" * 60)
    log.info("  SCHEDULER INICIADO")
    log.info("  %s", datetime.now().strftime("%A %d/%m/%Y %H:%M:%S"))
    log.info("  Script objetivo : %s", SCRIPT)
    log.info("  Horarios diarios: %s", " | ".join(HORARIOS))
    log.info("  Log guardado en : %s", LOG_FILE)
    log.info("  Corre todos los días — detener con Ctrl+C")
    log.info("=" * 60)

    registrar_horarios()

    prox = schedule.next_run()
    if prox:
        log.info("⏭  Próxima ejecución: %s", prox.strftime("%A %d/%m/%Y %H:%M"))
    log.info("")

    fecha_hoy = datetime.now().date()

    while True:
        try:
            # Si cambió el día, re-registrar horarios y loguear el nuevo día
            hoy = datetime.now().date()
            if hoy != fecha_hoy:
                fecha_hoy = hoy
                log.info("📅  Nuevo día: %s — horarios siguen activos.", hoy.strftime("%A %d/%m/%Y"))
                registrar_horarios()

            schedule.run_pending()
            time.sleep(30)   # revisa cada 30 segundos

        except KeyboardInterrupt:
            log.info("")
            log.info("⛔  Scheduler detenido manualmente (Ctrl+C).")
            log.info("=" * 60)
            sys.exit(0)

        except Exception as e:
            # Error inesperado en el loop: loguear y seguir corriendo
            log.exception("⚠️  Error inesperado en el loop del scheduler: %s", e)
            log.warning("   Reintentando en 60 segundos …")
            time.sleep(60)
            registrar_horarios()   # re-registrar por si schedule quedó en mal estado


if __name__ == "__main__":
    main()