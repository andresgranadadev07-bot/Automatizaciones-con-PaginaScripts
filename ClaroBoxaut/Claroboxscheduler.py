"""
=============================================================
  SCHEDULER – CLARO BOX
=============================================================
  Este script corre todo el día en segundo plano.
  Espera las dos ventanas de ejecución y lanza la
  automatización principal en cada una:

      08:00 AM  →  filtra fecha de HOY     → envía correo
      04:00 PM  →  filtra fecha de MAÑANA  → envía correo

  Cómo usarlo:
    1. Abre una terminal (CMD o PowerShell)
    2. Ejecuta:  python ClaroBox_scheduler.py
    3. Déjalo corriendo (minimiza la ventana)
    4. Corre todos los días (lunes a domingo) sin límite de hora
    5. Se detiene solo con Ctrl+C

  Requisitos:
    - ClaroBox_automatizacion.py en la MISMA carpeta
=============================================================
"""

import os
import sys
import time
import logging
import subprocess
from datetime import datetime, timedelta

# ─────────────────────────────────────────────────────────────
#  CONFIGURACIÓN
# ─────────────────────────────────────────────────────────────

# Horas de ejecución  (hora, minuto)
HORARIO_MANANA = (8,  0)   # 08:00 AM → modo HOY
HORARIO_TARDE  = (16, 0)   # 04:00 PM → modo MAÑANA

# Tolerancia en segundos: si el scheduler despertó un poco tarde,
# igual dispara si no han pasado más de N segundos de la hora objetivo.
TOLERANCIA_SEG = 90

# Ruta al script principal (se asume misma carpeta que este scheduler)
CARPETA_SCRIPT    = os.path.dirname(os.path.abspath(__file__))
SCRIPT_PRINCIPAL  = os.path.join(CARPETA_SCRIPT, "ClaroBox_automatizacion.py")

# ─────────────────────────────────────────────────────────────
#  LOGGING
# ─────────────────────────────────────────────────────────────
import tempfile
LOG_PATH = os.path.join(tempfile.gettempdir(), "clarobox_scheduler.txt")

logging.basicConfig(
    level=logging.INFO,
    format="[%(asctime)s]  %(message)s",
    datefmt="%H:%M:%S",
    handlers=[
        logging.StreamHandler(sys.stdout),
        logging.FileHandler(LOG_PATH, encoding="utf-8")
    ]
)
log = logging.getLogger(__name__)

# ─────────────────────────────────────────────────────────────
#  UTILIDADES
# ─────────────────────────────────────────────────────────────

def segundos_hasta(hora: int, minuto: int) -> float:
    """Devuelve los segundos que faltan para la próxima ocurrencia de hora:minuto."""
    ahora    = datetime.now()
    objetivo = ahora.replace(hour=hora, minute=minuto, second=0, microsecond=0)
    if objetivo <= ahora:
        objetivo += timedelta(days=1)
    return (objetivo - ahora).total_seconds()


def hora_pasada_por_poco(hora: int, minuto: int) -> bool:
    """
    Devuelve True si la hora objetivo ya pasó pero dentro de la tolerancia.
    Útil para el caso en que el scheduler se inicia justo antes/durante la hora.
    """
    ahora    = datetime.now()
    objetivo = ahora.replace(hour=hora, minute=minuto, second=0, microsecond=0)
    diff     = (ahora - objetivo).total_seconds()
    return 0 <= diff <= TOLERANCIA_SEG


def hora_actual_hhmmss() -> str:
    return datetime.now().strftime("%H:%M:%S")


def lanzar_automatizacion(modo: str):
    """
    Ejecuta ClaroBox_automatizacion.py pasándole el modo como argumento.
    El script principal lee sys.argv[1] si se le pasa, sino lo detecta por hora.
    """
    if not os.path.exists(SCRIPT_PRINCIPAL):
        log.error(f"No se encontró el script principal: {SCRIPT_PRINCIPAL}")
        log.error("Asegúrate de que ClaroBox_automatizacion.py esté en la misma carpeta.")
        return

    etiqueta = "HOY (8 AM)" if modo == "hoy" else "MAÑANA (4 PM)"
    log.info(f"  🚀  Lanzando automatización – Modo: {etiqueta} …")

    try:
        # Pasamos el modo como argumento para que el script no tenga que
        # inferir la hora (útil si hay pequeño desfase de segundos).
        resultado = subprocess.run(
            [sys.executable, SCRIPT_PRINCIPAL, modo],
            check=False   # No lanzar excepción si el script falla; ya logea internamente
        )
        if resultado.returncode == 0:
            log.info(f"  ✔  Automatización completada (modo={modo}).")
        else:
            log.warning(f"  ⚠  Automatización terminó con código {resultado.returncode}.")
    except Exception as e:
        log.error(f"  Error al lanzar el script principal: {e}")


# ─────────────────────────────────────────────────────────────
#  MAIN – BUCLE PRINCIPAL DEL SCHEDULER
# ─────────────────────────────────────────────────────────────
def main():
    log.info("╔" + "═" * 55 + "╗")
    log.info("║   ⏰  SCHEDULER CLARO BOX – INICIANDO                 ║")
    log.info(f"║   {datetime.now().strftime('%A %d/%m/%Y  %H:%M:%S')}                       ║")
    log.info(f"║   Ejecuciones: {HORARIO_MANANA[0]:02d}:{HORARIO_MANANA[1]:02d} (hoy) y "
             f"{HORARIO_TARDE[0]:02d}:{HORARIO_TARDE[1]:02d} (mañana)            ║")
    log.info("║   Corre todos los días (lunes a domingo) sin límite   ║")
    log.info("╚" + "═" * 55 + "╝")
    log.info(f"  Log guardado en: {LOG_PATH}")
    log.info("")

    # Registrar qué disparos ya se hicieron HOY para no repetir
    disparos_hoy = set()
    fecha_hoy    = datetime.now().date()

    # ── Detectar si el scheduler arrancó justo cuando debía disparar ──
    for hora, minuto, modo in [(*HORARIO_MANANA, "hoy"), (*HORARIO_TARDE, "manana")]:
        if hora_pasada_por_poco(hora, minuto):
            log.info(f"  Detectado que {hora:02d}:{minuto:02d} acaba de pasar → disparando ahora.")
            lanzar_automatizacion(modo)
            disparos_hoy.add(modo)

    while True:
        ahora      = datetime.now()
        fecha_loop = ahora.date()

        # Resetear disparos si cambió el día (nuevo día = nuevos disparos)
        if fecha_loop != fecha_hoy:
            log.info(f"  ✅  Nuevo día ({fecha_loop.strftime('%A %d/%m/%Y')}) → reiniciando registro de disparos.")
            disparos_hoy = set()
            fecha_hoy    = fecha_loop

        # ── Verificar si es hora de disparar 8 AM ─────────────
        if "hoy" not in disparos_hoy:
            seg_manana = segundos_hasta(*HORARIO_MANANA)
            if seg_manana > 86000:
                # Ya pasó la hora de las 8 AM de hoy sin haberla disparado
                ahora_h = ahora.replace(hour=HORARIO_MANANA[0], minute=HORARIO_MANANA[1],
                                        second=0, microsecond=0)
                if ahora > ahora_h:
                    log.info("  La hora de las 08:00 ya pasó sin haber disparado → ejecutando ahora.")
                    lanzar_automatizacion("hoy")
                    disparos_hoy.add("hoy")
            elif seg_manana <= 30:
                log.info(f"  ⏰  Son las {hora_actual_hhmmss()} → disparando turno de 08:00 AM …")
                time.sleep(max(0, seg_manana))   # espera el segundo exacto
                lanzar_automatizacion("hoy")
                disparos_hoy.add("hoy")

        # ── Verificar si es hora de disparar 4 PM ─────────────
        if "manana" not in disparos_hoy:
            seg_tarde = segundos_hasta(*HORARIO_TARDE)
            if seg_tarde <= 30:
                log.info(f"  ⏰  Son las {hora_actual_hhmmss()} → disparando turno de 04:00 PM …")
                time.sleep(max(0, seg_tarde))    # espera el segundo exacto
                lanzar_automatizacion("manana")
                disparos_hoy.add("manana")

        # ── Calcular cuánto dormir hasta el próximo evento ────
        eventos_pendientes = []
        if "hoy"    not in disparos_hoy:
            eventos_pendientes.append(segundos_hasta(*HORARIO_MANANA))
        if "manana" not in disparos_hoy:
            eventos_pendientes.append(segundos_hasta(*HORARIO_TARDE))

        if not eventos_pendientes:
            # Ambos disparos hechos hoy → dormir hasta las 08:00 de mañana
            seg_prox_dia = segundos_hasta(*HORARIO_MANANA)
            mins, segs   = divmod(int(seg_prox_dia), 60)
            horas, mins2 = divmod(mins, 60)
            log.info(f"  ✅  Ambos turnos de hoy completados. "
                     f"Próximo disparo en {horas}h {mins2:02d}m (08:00 de mañana).")
            # Dormir hasta 60 seg antes de las 8 AM del día siguiente
            time.sleep(max(60, seg_prox_dia - 60))
            continue

        # Dormir hasta 60 seg antes del próximo evento (polling fino)
        prox_evento  = min(eventos_pendientes)
        dormir       = max(30, prox_evento - 60)   # mínimo 30 seg de polling

        mins, segs   = divmod(int(prox_evento), 60)
        horas, mins2 = divmod(mins, 60)

        if horas > 0:
            log.info(f"  💤  Próximo evento en {horas}h {mins2:02d}m {segs:02d}s  "
                     f"→ durmiendo {int(dormir)}s …")
        else:
            log.info(f"  💤  Próximo evento en {mins}m {segs:02d}s  "
                     f"→ durmiendo {int(dormir)}s …")

        time.sleep(dormir)


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        log.info("\n[INTERRUMPIDO]  Scheduler detenido manualmente con Ctrl+C.")
        sys.exit(0)