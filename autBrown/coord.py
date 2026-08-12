"""
=============================================================
  CALIBRADOR DE CANVAS – BROWNFIELD OTC R3
=============================================================
  Úsalo UNA SOLA VEZ para definir el área de captura exacta.

  Instrucciones:
    1. Abre Power BI Desktop con el informe BROWNFIELD.
    2. Maximiza la ventana (WIN + ↑ o botón maximizar).
    3. Cierra los paneles laterales de Power BI si están abiertos
       (Visualizaciones / Datos / Filtros) para que el canvas
       quede igual que cuando corre la automatización.
    4. Ejecuta este script:
           python calibrar_canvas.py
    5. Tendrás 5 segundos para ir a Power BI antes de que
       empiece a escuchar tus clics.
    6. Haz clic en las 3 esquinas del área que quieres capturar:
           Clic 1 → esquina SUPERIOR IZQUIERDA del canvas
           Clic 2 → esquina SUPERIOR DERECHA del canvas
           Clic 3 → esquina INFERIOR DERECHA del canvas
    7. El script guarda las coordenadas en canvas_coords.json
       y muestra una vista previa de la captura.

  Nota: solo necesitas repetir este proceso si cambias la
  resolución del monitor o mueves Power BI a otro monitor.
=============================================================
"""

import os
import sys
import time
import json
from datetime import datetime

try:
    import pyautogui
    from pynput import mouse
    from PIL import ImageGrab, Image, ImageDraw
except ImportError as e:
    print(f"\n[ERROR] Falta una dependencia: {e}")
    print("Ejecuta:  pip install pyautogui pillow pynput")
    sys.exit(1)

# ── Archivo donde se guardan las coordenadas ──────────────────
RUTA_COORDS = os.path.join(
    os.path.dirname(os.path.abspath(__file__)), "canvas_coords.json"
)
RUTA_PREVIEW = os.path.join(
    os.path.dirname(os.path.abspath(__file__)), "canvas_preview.png"
)

# ─────────────────────────────────────────────────────────────
#  CAPTURA DE 3 CLICS
# ─────────────────────────────────────────────────────────────
clics = []          # lista de (x, y) registrados
escuchando = True   # bandera para detener el listener

NOMBRES_CLIC = [
    "esquina SUPERIOR IZQUIERDA",
    "esquina SUPERIOR DERECHA",
    "esquina INFERIOR DERECHA",
]


def on_click(x, y, button, pressed):
    """Callback del listener de mouse – registra solo clicks izquierdos."""
    global escuchando

    if button != mouse.Button.left or not pressed:
        return   # ignorar botón derecho y eventos de soltar

    clics.append((x, y))
    n = len(clics)
    print(f"  ✔  Clic {n}/3 registrado en ({x}, {y})  ←  {NOMBRES_CLIC[n - 1]}")

    if n >= 3:
        escuchando = False
        return False   # detiene el listener


def capturar_3_puntos() -> tuple:
    """
    Espera 3 clics del usuario y devuelve (left, top, right, bottom)
    calculado a partir de los 3 puntos.
    """
    global clics, escuchando
    clics = []
    escuchando = True

    print("\n" + "═" * 55)
    print("  CALIBRADOR DE CANVAS")
    print("═" * 55)
    print()
    print("  Tienes 5 segundos para ir a Power BI y dejar")
    print("  el cursor listo sobre la ESQUINA SUPERIOR IZQUIERDA")
    print("  del área que quieres capturar.")
    print()

    for i in range(10, 0, -1):
        print(f"  Iniciando en {i}…", end="\r", flush=True)
        time.sleep(1)
    print()
    print("  ¡Ahora! Haz clic en las 3 esquinas:")
    print()
    for nombre in NOMBRES_CLIC:
        print(f"    → {nombre}")
    print()

    with mouse.Listener(on_click=on_click) as listener:
        listener.join()

    x1, y1 = clics[0]   # superior izquierda
    x2, y2 = clics[1]   # superior derecha
    x3, y3 = clics[2]   # inferior derecha

    # El rectángulo se forma así:
    #   left  = x del punto 1 (sup izq)
    #   top   = y del punto 1 (sup izq)   ← misma fila que punto 2
    #   right = x del punto 2 (sup der)   ← misma columna que punto 3
    #   bottom= y del punto 3 (inf der)
    left   = min(x1, x2, x3)
    top    = min(y1, y2, y3)
    right  = max(x1, x2, x3)
    bottom = max(y1, y2, y3)

    return left, top, right, bottom


# ─────────────────────────────────────────────────────────────
#  GUARDAR Y VERIFICAR
# ─────────────────────────────────────────────────────────────
def guardar_coordenadas(left, top, right, bottom):
    datos = {
        "left":        left,
        "top":         top,
        "right":       right,
        "bottom":      bottom,
        "ancho_px":    right - left,
        "alto_px":     bottom - top,
        "calibrado_el": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    with open(RUTA_COORDS, "w", encoding="utf-8") as f:
        json.dump(datos, f, indent=4, ensure_ascii=False)
    print(f"\n  Coordenadas guardadas en: {RUTA_COORDS}")
    print(f"    left={left}  top={top}  right={right}  bottom={bottom}")
    print(f"    Área: {right - left} × {bottom - top} px")


def mostrar_preview(left, top, right, bottom):
    """Toma la captura del área definida y la guarda como preview."""
    print("\n  Tomando captura de prueba …")
    time.sleep(0.5)
    try:
        captura = ImageGrab.grab(bbox=(left, top, right, bottom))

        # Dibuja un borde rojo para confirmar visualmente el área
        borde = ImageDraw.Draw(captura)
        w, h = captura.size
        borde.rectangle([0, 0, w - 1, h - 1], outline="red", width=3)

        captura.save(RUTA_PREVIEW, "PNG")
        print(f"  Vista previa guardada en: {RUTA_PREVIEW}")
        print("  Ábrela para confirmar que el área es la correcta.")

        # Abrir automáticamente con el visor de Windows
        os.startfile(RUTA_PREVIEW)
    except Exception as e:
        print(f"  No se pudo generar la vista previa: {e}")


def pedir_confirmacion(left, top, right, bottom) -> bool:
    """Pregunta al usuario si el área capturada es correcta."""
    print()
    respuesta = input("  ¿El área de la vista previa es correcta? (s/n): ").strip().lower()
    return respuesta in ("s", "si", "sí", "y", "yes", "")


# ─────────────────────────────────────────────────────────────
#  MAIN
# ─────────────────────────────────────────────────────────────
def main():
    print()
    print("╔" + "═" * 53 + "╗")
    print("║   CALIBRADOR DE CANVAS – BROWNFIELD OTC R3        ║")
    print("╚" + "═" * 53 + "╝")

    intentos = 0
    while True:
        intentos += 1
        if intentos > 1:
            print(f"\n  Intento {intentos} – vuelve a hacer clic en las 3 esquinas.")

        left, top, right, bottom = capturar_3_puntos()

        # Validar que el área tiene sentido
        if (right - left) < 200 or (bottom - top) < 150:
            print(f"\n  ⚠  Área muy pequeña ({right - left}×{bottom - top} px). Inténtalo de nuevo.")
            continue

        mostrar_preview(left, top, right, bottom)

        if pedir_confirmacion(left, top, right, bottom):
            guardar_coordenadas(left, top, right, bottom)
            break
        else:
            print("  Vamos a intentarlo de nuevo.")
            # Eliminar preview incorrecto
            try:
                os.remove(RUTA_PREVIEW)
            except Exception:
                pass

    print()
    print("╔" + "═" * 53 + "╗")
    print("║   ✅  CALIBRACIÓN COMPLETADA                       ║")
    print("║                                                     ║")
    print("║   Ahora puedes ejecutar Brown.py normalmente.      ║")
    print("║   Usará estas coordenadas en cada automatización.  ║")
    print("╚" + "═" * 53 + "╝")
    print()


if __name__ == "__main__":
    main()