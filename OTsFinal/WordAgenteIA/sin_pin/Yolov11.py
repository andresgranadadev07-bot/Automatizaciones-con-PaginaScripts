from docx import Document
from ultralytics import YOLO
from PIL import Image
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
import io, os, zipfile, re
from collections import Counter

# ============================================================
# CONFIGURACIÓN
# ============================================================
WORD_PATH = r"D:\OneDrive - Comunicacion Celular S.A.- Comcel S.A\Documentos\CLARO\WordAgenteIA\MOCOA - OT4982808.docx"
MODELO_PATH = "runs/detect/train/weights/best.pt"
CONFIANZA_MINIMA = 0.45
EXCEL_SALIDA = "reporte_pins.xlsx"

# Tamaño mínimo para considerar que es una foto real (no logo/icono)
TAMANIO_MINIMO_KB  = 15     # archivos menores a esto son logos/iconos
PIXELES_MINIMOS_W  = 150    # ancho mínimo en píxeles
PIXELES_MINIMOS_H  = 150    # alto mínimo en píxeles
# ============================================================


def leer_relaciones(word_path):
    """Lee el mapeo rId -> archivo desde document.xml.rels"""
    rel_map = {}
    with zipfile.ZipFile(word_path, 'r') as z:
        rels = z.read('word/_rels/document.xml.rels').decode('utf-8')
        for m in re.finditer(r'Id="(rId\d+)".*?Target="([^"]+)"', rels):
            rid, target = m.group(1), m.group(2)
            if 'media' in target:
                rel_map[rid] = target.replace('media/', '')
    return rel_map


def leer_rids_en_orden(word_path):
    """
    Lee los rId de imágenes en el orden en que aparecen en el documento.
    Respeta duplicados: si rId22 aparece 3 veces, son 3 apariciones reales en el Word.
    """
    with zipfile.ZipFile(word_path, 'r') as z:
        xml = z.read('word/document.xml').decode('utf-8', errors='ignore')

    # Extraer todos los r:embed en el orden que aparecen
    refs_en_orden = re.findall(r'r:embed="(rId\d+)"', xml)
    return refs_en_orden


def es_logo(imagen_pil, size_bytes):
    """Detecta si una imagen es logo/icono basándose en tamaño y dimensiones"""
    w, h = imagen_pil.size
    size_kb = size_bytes / 1024
    return size_kb < TAMANIO_MINIMO_KB or w < PIXELES_MINIMOS_W or h < PIXELES_MINIMOS_H


def extraer_imagenes(word_path, rel_map, refs_en_orden):
    """
    Extrae imágenes en el orden del documento, incluyendo duplicados.
    Excluye logos/iconos pequeños (como el del header).
    """
    imagenes = []
    omitidas = []

    with zipfile.ZipFile(word_path, 'r') as z:
        for pos, rid in enumerate(refs_en_orden):
            archivo = rel_map.get(rid)
            if not archivo:
                print(f"   ⚠️  {rid} no está en relaciones del documento (posiblemente en header/footer) → omitido")
                continue

            ruta_zip = f"word/media/{archivo}"
            try:
                data = z.read(ruta_zip)
                img = Image.open(io.BytesIO(data)).convert("RGB")

                if es_logo(img, len(data)):
                    omitidas.append(archivo)
                    print(f"   🔴 {archivo} ({len(data)/1024:.1f}KB, {img.size[0]}x{img.size[1]}px) → LOGO/ICONO omitido")
                    continue

                # Nombre incluye posición para diferenciar duplicados
                nombre = f"pos{pos+1:02d}_{archivo}"
                imagenes.append({
                    "posicion":  pos + 1,
                    "rid":       rid,
                    "archivo":   archivo,
                    "nombre":    nombre,
                    "imagen":    img,
                    "size_kb":   round(len(data) / 1024, 1),
                    "dimensiones": f"{img.size[0]}x{img.size[1]}"
                })

            except Exception as e:
                print(f"   ⚠️  Error leyendo {archivo}: {e}")

    return imagenes, omitidas


def guardar_imagenes_sin_pin(resultados, imagenes):
    """Guarda solo las imágenes que NO tienen pin en una carpeta"""
    carpeta = "sin_pin"
    os.makedirs(carpeta, exist_ok=True)
    
    # Crear un mapeo de posición a resultado
    resultado_por_pos = {r["posicion"]: r for r in resultados}
    
    # Guardar solo las imágenes sin pin
    guardadas = 0
    for img_data in imagenes:
        pos = img_data["posicion"]
        if resultado_por_pos[pos]["tiene_pin"] == False:
            ruta = os.path.join(carpeta, img_data["nombre"] + ".jpg")
            img_data["imagen"].save(ruta, "JPEG", quality=95)
            guardadas += 1
    
    return carpeta, guardadas


def detectar_pin(modelo, imagen_pil):
    """Corre YOLO y retorna lista de detecciones"""
    results = modelo(imagen_pil, verbose=False)
    detecciones = []
    for result in results:
        for box in result.boxes:
            conf  = float(box.conf[0])
            clase = modelo.names[int(box.cls[0])]
            detecciones.append({"clase": clase, "confianza": round(conf * 100, 1)})
    return detecciones


def generar_excel(resultados, omitidas, excel_path):
    """Genera reporte Excel con colores, resumen y nota sobre logos omitidos"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Reporte Pins"

    # Estilos
    verde    = PatternFill("solid", fgColor="C6EFCE")
    rojo     = PatternFill("solid", fgColor="FFC7CE")
    azul_enc = PatternFill("solid", fgColor="2E4057")
    azul_res = PatternFill("solid", fgColor="BDD7EE")
    gris_om  = PatternFill("solid", fgColor="EDEDED")
    f_enc    = Font(bold=True, size=11, color="FFFFFF")
    f_res    = Font(bold=True, size=11)
    centro   = Alignment(horizontal="center", vertical="center")

    # Encabezados
    cols = ["Pos.", "Archivo imagen", "Dimensiones", "Tamaño (KB)",
            "¿Tiene Pin?", "Confianza (%)", "Detecciones"]
    ws.append(cols)
    for col in range(1, len(cols) + 1):
        c = ws.cell(row=1, column=col)
        c.font = f_enc
        c.fill = azul_enc
        c.alignment = centro

    total_pin = 0
    total_no  = 0

    for r in resultados:
        tiene    = r["tiene_pin"]
        conf_str = f"{r['mejor_confianza']}%" if tiene else "—"
        obj_str  = ", ".join([f"{d['clase']} ({d['confianza']}%)" for d in r["detecciones"]]) or "Ninguno"
        estado   = "✅ SÍ" if tiene else "❌ NO"

        ws.append([
            r["posicion"],
            r["archivo"],
            r["dimensiones"],
            r["size_kb"],
            estado,
            conf_str,
            obj_str
        ])

        fill = verde if tiene else rojo
        for col in range(1, 8):
            c = ws.cell(row=ws.max_row, column=col)
            c.fill = fill
            c.alignment = centro

        if tiene: total_pin += 1
        else:     total_no  += 1

    # Separador
    ws.append([])

    # Logos omitidos
    if omitidas:
        ws.append(["", "LOGOS/ICONOS EXCLUIDOS DEL ANÁLISIS", "", "", "", "", ""])
        ws.cell(row=ws.max_row, column=2).font = Font(bold=True, italic=True)
        for logo in omitidas:
            ws.append(["", f"  → {logo}", "", "", "⛔ LOGO", "", "Excluido por ser icono pequeño"])
            for col in range(1, 8):
                ws.cell(row=ws.max_row, column=col).fill = gris_om
                ws.cell(row=ws.max_row, column=col).alignment = centro

    # Resumen final
    ws.append([])
    resumen = [
        ["", "TOTAL FOTOS ANALIZADAS",    "", len(resultados), "", "", ""],
        ["", "✅  CON pin de mapa",        "", total_pin,       "", "", ""],
        ["", "❌  SIN pin de mapa",         "", total_no,        "", "", ""],
        ["", "⛔  Logos/iconos excluidos", "", len(omitidas),   "", "", ""],
    ]
    for fila in resumen:
        ws.append(fila)
        for col in range(1, 5):
            c = ws.cell(row=ws.max_row, column=col)
            c.font  = f_res
            c.fill  = azul_res
            c.alignment = centro

    # Anchos
    for letra, ancho in zip(["A","B","C","D","E","F","G"], [6, 25, 14, 12, 14, 14, 45]):
        ws.column_dimensions[letra].width = ancho

    wb.save(excel_path)
    return total_pin, total_no


def main():
    print("=" * 62)
    print("  🗺️   DETECTOR DE PINS EN WORD  —  v3.0")
    print("=" * 62)

    if not os.path.exists(WORD_PATH):
        print(f"\n❌ No se encontró el Word:\n   {WORD_PATH}")
        return

    if not os.path.exists(MODELO_PATH):
        print(f"\n❌ No se encontró el modelo:\n   {MODELO_PATH}")
        print("   → Primero ejecuta entrenar.py")
        return

    # Cargar modelo
    print("\n🤖 Cargando modelo YOLO...")
    modelo = YOLO(MODELO_PATH)

    print(f"\n📄 Leyendo Word: {os.path.basename(WORD_PATH)}")

    # 1. Leer relaciones rId -> archivo
    rel_map = leer_relaciones(WORD_PATH)
    print(f"   → Archivos de imagen en relaciones: {len(rel_map)}")

    # 2. Leer orden de aparición (con duplicados)
    refs = leer_rids_en_orden(WORD_PATH)
    print(f"   → Apariciones totales en el documento (con duplicados): {len(refs)}")
    conteo = Counter(refs)
    duplicadas = {rid: c for rid, c in conteo.items() if c > 1}
    if duplicadas:
        print(f"   → Imágenes que se repiten en el Word:")
        for rid, c in duplicadas.items():
            print(f"      {rel_map.get(rid,'?')} aparece {c} veces")

    # 3. Extraer imágenes (con filtro de logos)
    print(f"\n🖼️  Extrayendo imágenes...")
    imagenes, omitidas = extraer_imagenes(WORD_PATH, rel_map, refs)
    print(f"\n📊 Fotos reales a analizar : {len(imagenes)}")
    print(f"   Logos/iconos excluidos  : {len(omitidas)}")

    if not imagenes:
        print("⚠️  No se encontraron fotos reales.")
        return

    # 4. Analizar con YOLO
    print(f"\n🔍 Analizando (confianza mínima: {int(CONFIANZA_MINIMA*100)}%)...")
    resultados = []

    for img_data in imagenes:
        i   = img_data["posicion"]
        nom = img_data["nombre"]
        print(f"   [{i}/{len(refs)}] {nom}...", end=" ")

        dets   = detectar_pin(modelo, img_data["imagen"])
        validas = [d for d in dets if d["confianza"] >= CONFIANZA_MINIMA * 100]
        tiene  = len(validas) > 0
        mejor  = max([d["confianza"] for d in validas], default=0)

        print("✅ PIN detectado" if tiene else "❌ Sin pin")

        resultados.append({
            "posicion":        img_data["posicion"],
            "archivo":         img_data["archivo"],
            "dimensiones":     img_data["dimensiones"],
            "size_kb":         img_data["size_kb"],
            "tiene_pin":       tiene,
            "mejor_confianza": mejor,
            "detecciones":     validas
        })

    # 6. Generar Excel
    print(f"\n📊 Generando reporte Excel...")
    con_pin, sin_pin = generar_excel(resultados, omitidas, EXCEL_SALIDA)

    # 7. Guardar imágenes sin pin
    print(f"\n💾 Guardando imágenes sin pin...")
    carpeta_sin_pin, guardadas = guardar_imagenes_sin_pin(resultados, imagenes)

    # Resumen
    print("\n" + "=" * 62)
    print(f"  ✅  ANÁLISIS COMPLETO")
    print("=" * 62)
    print(f"  📸  Apariciones en el Word (con duplicados) : {len(refs)}")
    print(f"  🖼️   Fotos reales analizadas               : {len(imagenes)}")
    print(f"  ⛔   Logos/iconos excluidos                 : {len(omitidas)}")
    print(f"  🗺️   Imágenes CON pin de mapa              : {con_pin}")
    print(f"  ❌   Imágenes SIN pin de mapa               : {sin_pin}")
    print(f"  📁  Imágenes sin pin en carpeta            : ./{carpeta_sin_pin}/ ({guardadas} guardadas)")
    print(f"  📋  Reporte Excel en                        : {EXCEL_SALIDA}")
    print("=" * 62)

    if duplicadas:
        print("\n💡 NOTA: Hay imágenes que aparecen repetidas en el Word:")
        for rid, c in duplicadas.items():
            print(f"   → {rel_map.get(rid,'?')} aparece {c} veces (todas analizadas)")


if __name__ == "__main__":
    main()