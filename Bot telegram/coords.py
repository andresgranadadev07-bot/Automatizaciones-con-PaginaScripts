import pyautogui
import time

print("Pon el mouse sobre la celda en 5 segundos...")

time.sleep(5)

x, y = pyautogui.position()

print("X =", x)
print("Y =", y)