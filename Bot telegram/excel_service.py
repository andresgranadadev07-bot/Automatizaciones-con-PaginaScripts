import pandas as pd

ARCHIVO_EXCEL = "MDA_JULIO_2026.xlsx"


def buscar_lugar(nombre_lugar):
    df = pd.read_excel(ARCHIVO_EXCEL)
    df.columns = df.columns.str.strip()

    fila = df[
        df["POBLACION"].astype(str).str.upper()
        == nombre_lugar.upper()
    ]

    if fila.empty:
        return None

    fila = fila.iloc[0]

    columnas = [
        "LUN-AM", "LUN-PM",
        "MAR-AM", "MAR-PM",
        "MIE-AM", "MIE-PM",
        "JUE-AM", "JUE-PM",
        "VIE-AM", "VIE-PM",
        "SAB-AM", "SAB-PM"
    ]

    cupos = []

    for columna in columnas:
        valor = fila[columna]

        if pd.notna(valor) and valor > 0:
            dia, franja = columna.split("-")

            cupos.append({
                "dia": dia,
                "franja": franja,
                "cupos": int(valor)
            })

    return cupos