import pyautogui
import time

print("NO TOQUES EL MOUSE")
print("Voy en 5 segundos...")

time.sleep(5)

pyautogui.moveTo(1114, 757, duration=1)
pyautogui.doubleClick()

print("Listo") 