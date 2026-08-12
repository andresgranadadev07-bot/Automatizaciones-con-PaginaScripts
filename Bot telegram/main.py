from excel_service import buscar_lugar
from oracle_service import OracleBot
import traceback

ciudad = input("Ciudad: ").strip()

cupos = buscar_lugar(ciudad)

if not cupos:
    print("❌ Ciudad no encontrada en Excel")
    exit()

print("📋 Cupos encontrados:")
for c in cupos:
    print(c)

bot = OracleBot()

try:
    bot.iniciar()
    bot.abrir_cuota()
    bot.buscar_ciudad(ciudad)
    bot.esperar_tabla()

    exito = False

    for cupo in cupos:
        print(
            f"\n🔍 Probando "
            f"{cupo['dia']} "
            f"{cupo['franja']} "
            f"{cupo['cupos']} cupos"
        )

        exito = bot.abrir_cupo(
            cupo["dia"],
            cupo["franja"],
            cupo["cupos"]
        )

        if exito:
            print("✅ SUCCESS")
            break

    if not exito:
        print("⚠️ No se encontraron cupos disponibles")

except Exception:
    print("❌ ERROR COMPLETO:")
    traceback.print_exc()

finally:
    input("ENTER para cerrar")
    bot.cerrar()