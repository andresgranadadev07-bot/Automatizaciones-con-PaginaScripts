"""
fusionar_hojas.py
-----------------
Consolida todas las hojas de OTSABOCCID.xls en la primera hoja,
eliminando duplicados por la columna WMWON (o WMWOÑ) en cada paso.

Uso:
    python fusionar_hojas.py

Requisitos:
    pip install openpyxl xlrd xlwt
    (para .xls antiguo se necesita xlrd==1.2.0 para leer y xlwt para escribir)
    Si el archivo ya es .xlsx basta con openpyxl.
"""

import os
import sys

# ── Intentar importar las librerías necesarias ──────────────────────────────
try:
    import openpyxl
except ImportError:
    print("Instalando openpyxl...")
    os.system(f"{sys.executable} -m pip install openpyxl --quiet")
    import openpyxl

try:
    import xlrd
    import xlwt
    from xlutils.copy import copy as xlutils_copy
except ImportError:
    print("Instalando xlrd 1.2.0, xlwt y xlutils (soporte .xls)...")
    os.system(f"{sys.executable} -m pip install \"xlrd==1.2.0\" xlwt xlutils --quiet")
    import xlrd
    import xlwt
    from xlutils.copy import copy as xlutils_copy

# ── Configuración ────────────────────────────────────────────────────────────
RUTA_ARCHIVO = r"C:\Users\38518871\Downloads\OTSABOCCID.xls"
NOMBRE_COLUMNA = "WMWOÑ"


def encontrar_columna(fila_encabezado: list, nombre: str) -> int:
    """Devuelve el índice (0-based) de la columna con ese nombre. -1 si no existe."""
    nombre_limpio = nombre.strip().upper()
    for i, celda in enumerate(fila_encabezado):
        if str(celda).strip().upper() == nombre_limpio:
            return i
    return -1


def eliminar_duplicados(datos: list[list], col_idx: int) -> list[list]:
    """
    Recibe lista de filas (sin encabezado), elimina filas duplicadas
    basándose en el valor de col_idx. Mantiene la primera aparición.
    """
    vistos = set()
    resultado = []
    for fila in datos:
        clave = fila[col_idx] if col_idx < len(fila) else None
        if clave not in vistos:
            vistos.add(clave)
            resultado.append(fila)
    return resultado


def leer_hoja_xls(libro_xls, num_hoja: int) -> tuple[list, list[list]]:
    """Lee una hoja .xls y devuelve (encabezado, filas_de_datos)."""
    hoja = libro_xls.sheet_by_index(num_hoja)
    if hoja.nrows == 0:
        return [], []
    encabezado = [str(c) if c is not None else "" for c in hoja.row_values(0)]
    datos = []
    for r in range(1, hoja.nrows):
        datos.append(list(hoja.row_values(r)))
    return encabezado, datos


def main():
    if not os.path.exists(RUTA_ARCHIVO):
        print(f"ERROR: No se encontró el archivo:\n  {RUTA_ARCHIVO}")
        sys.exit(1)

    extension = os.path.splitext(RUTA_ARCHIVO)[1].lower()

    # ── Leer todas las hojas ─────────────────────────────────────────────────
    print(f"Leyendo: {RUTA_ARCHIVO}")

    if extension == ".xls":
        libro_xls = xlrd.open_workbook(RUTA_ARCHIVO, formatting_info=True)
        num_hojas = libro_xls.nsheets
        print(f"Hojas encontradas: {num_hojas}")

        hojas_datos = []
        encabezado_base = None

        for i in range(num_hojas):
            enc, datos = leer_hoja_xls(libro_xls, i)
            nombre_hoja = libro_xls.sheet_names()[i]
            print(f"  Hoja {i+1}: '{nombre_hoja}' — {len(datos)} filas de datos")
            if enc:
                if encabezado_base is None:
                    encabezado_base = enc
                hojas_datos.append((nombre_hoja, enc, datos))

    elif extension in (".xlsx", ".xlsm"):
        wb = openpyxl.load_workbook(RUTA_ARCHIVO)
        num_hojas = len(wb.sheetnames)
        print(f"Hojas encontradas: {num_hojas}")

        hojas_datos = []
        encabezado_base = None

        for nombre_hoja in wb.sheetnames:
            ws = wb[nombre_hoja]
            filas = list(ws.iter_rows(values_only=True))
            if not filas:
                continue
            enc = [str(c) if c is not None else "" for c in filas[0]]
            datos = [list(fila) for fila in filas[1:] if any(c is not None for c in fila)]
            print(f"  Hoja '{nombre_hoja}' — {len(datos)} filas de datos")
            if encabezado_base is None:
                encabezado_base = enc
            hojas_datos.append((nombre_hoja, enc, datos))
    else:
        print(f"Extensión no soportada: {extension}")
        sys.exit(1)

    if not hojas_datos:
        print("No se encontraron datos en el archivo.")
        sys.exit(1)

    # ── Paso 1: eliminar duplicados en cada hoja por separado ───────────────
    print("\n── Paso 1: Eliminando duplicados en cada hoja ──")
    hojas_limpias = []
    for nombre_hoja, enc, datos in hojas_datos:
        col_idx = encontrar_columna(enc, NOMBRE_COLUMNA)
        if col_idx == -1:
            print(f"  ADVERTENCIA: columna '{NOMBRE_COLUMNA}' no encontrada en '{nombre_hoja}'. Se omite.")
            hojas_limpias.append((nombre_hoja, enc, datos))
            continue
        antes = len(datos)
        datos_limpios = eliminar_duplicados(datos, col_idx)
        print(f"  '{nombre_hoja}': {antes} → {len(datos_limpios)} filas ({antes - len(datos_limpios)} duplicados eliminados)")
        hojas_limpias.append((nombre_hoja, enc, datos_limpios))

    # ── Paso 2: consolidar en la primera hoja ───────────────────────────────
    print("\n── Paso 2: Consolidando en la hoja base ──")
    _, enc_base, datos_base = hojas_limpias[0]
    col_idx_base = encontrar_columna(enc_base, NOMBRE_COLUMNA)

    for i in range(1, len(hojas_limpias)):
        nombre_hoja, enc_origen, datos_origen = hojas_limpias[i]
        print(f"  Pegando datos de '{nombre_hoja}' ({len(datos_origen)} filas) en la hoja base...")
        datos_base.extend(datos_origen)

        if col_idx_base != -1:
            antes = len(datos_base)
            datos_base = eliminar_duplicados(datos_base, col_idx_base)
            print(f"    → Duplicados eliminados en hoja base: {antes - len(datos_base)} | Total: {len(datos_base)} filas")

    # ── Paso 3: guardar resultado ────────────────────────────────────────────
    # Guardamos siempre como .xlsx para mayor compatibilidad
    nombre_salida = os.path.splitext(RUTA_ARCHIVO)[0] + "_CONSOLIDADO.xlsx"

    wb_out = openpyxl.Workbook()
    ws_out = wb_out.active
    ws_out.title = hojas_limpias[0][0]  # nombre de la primera hoja original

    # Escribir encabezado
    ws_out.append(enc_base)

    # Escribir datos consolidados
    for fila in datos_base:
        ws_out.append(fila)

    wb_out.save(nombre_salida)
    print(f"\n✅ Archivo consolidado guardado en:\n   {nombre_salida}")
    print(f"   Total de filas finales: {len(datos_base)}")


if __name__ == "__main__":
    main()