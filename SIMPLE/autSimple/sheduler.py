import schedule
import time
import logging
import sys
from datetime import datetime

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler("scheduler.log", encoding="utf-8")
    ]
)
logger = logging.getLogger(__name__)


def ejecutar():
    """Se dispara a las 7:00 AM. Solo corre si es día hábil."""
    if datetime.now().weekday() > 4:
        logger.info("Hoy es fin de semana — ejecución omitida.")
        return

    logger.info("=" * 60)
    logger.info("✅ SON LAS 7:00 AM — DISPARANDO AUTOMATIZACIÓN")
    logger.info("=" * 60)

    try:
        from simpeaut import ejecutar_automatizacion
        ejecutar_automatizacion()
        logger.info("✓ Automatización finalizada correctamente")
    except Exception as e:
        logger.error(f"❌ Error ejecutando la automatización: {e}")
        import traceback
        traceback.print_exc()


def status():
    """Imprime en terminal cada hora para confirmar que el scheduler sigue vivo."""
    ahora = datetime.now()
    dia = ahora.strftime("%A %d/%m/%Y")
    hora = ahora.strftime("%H:%M:%S")
    logger.info(f"[VIVO] {dia} {hora} — próxima ejecución: hoy/mañana a las 07:00 AM")


# ── PROGRAMACIÓN ──────────────────────────────────────────────────────────────
schedule.every().day.at("07:00").do(ejecutar)   # dispara la automatización
schedule.every().hour.do(status)                 # heartbeat en terminal


if __name__ == "__main__":
    logger.info("╔" + "=" * 56 + "╗")
    logger.info("║   SCHEDULER ACTIVO — Lunes a Viernes a las 7:00 AM  ║")
    logger.info("║   Heartbeat cada hora · Revisión interna cada 30s   ║")
    logger.info("╚" + "=" * 56 + "╝")
    logger.info("Presiona Ctrl+C para detener.\n")

    # Imprimir status de inmediato al arrancar
    status()

    while True:
        try:
            schedule.run_pending()
            time.sleep(30)
        except KeyboardInterrupt:
            logger.info("Scheduler detenido por el usuario.")
            sys.exit(0)
        except Exception as e:
            logger.error(f"Error en el loop: {e}")
            time.sleep(30)