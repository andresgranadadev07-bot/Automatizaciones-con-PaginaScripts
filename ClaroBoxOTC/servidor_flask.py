"""
servidor_flask.py
Servidor local que conecta el HTML con el script generador.
"""
import os, io, subprocess, sys, tempfile
from datetime import date, timedelta
from pathlib import Path

try:
    from flask import Flask, send_file, request, jsonify, send_from_directory
    from flask_cors import CORS
except ImportError:
    subprocess.check_call([sys.executable, "-m", "pip", "install",
                           "flask", "flask-cors"])
    from flask import Flask, send_file, request, jsonify, send_from_directory
    from flask_cors import CORS

BASE_DIR  = Path(__file__).parent.resolve()
SCRIPT_PY = BASE_DIR / "generar_excel_instalaciones.py"

sys.path.insert(0, str(BASE_DIR))
from generar_excel_instalaciones import ZONA_TO_ALIADO, get_data_from_db

app = Flask(__name__)
CORS(app)


@app.route("/")
def index():
    return send_from_directory(BASE_DIR, "generador_excel.html")


@app.route("/opciones")
def opciones():
    """Devuelve ciudades disponibles para Conectar Tv y Tabasco OC"""
    fecha = request.args.get("fecha", date.today().strftime("%Y-%m-%d")).strip()

    try:
        rows, fecha_usada = get_data_from_db(fecha)
    except Exception as e:
        print(f"[ERROR] BD no disponible: {e}")
        return jsonify({"error": "No se pudo conectar a la base de datos"}), 500

    mapa = {
        "CONECTAR": set(),
        "TABASCO": set()
    }
    
    for r in rows:
        zona = r.get("Zona", "")
        ciudad = str(r.get("Ciudad", "")).strip().upper()
        if not zona or not ciudad:
            continue
        
        aliado = ZONA_TO_ALIADO.get(zona)
        if aliado == "Conectar Tv":
            mapa["CONECTAR"].add(ciudad)
        elif aliado == "Tabasco OC":
            mapa["TABASCO"].add(ciudad)

    resultado = {
        "CONECTAR": sorted(mapa["CONECTAR"]),
        "TABASCO": sorted(mapa["TABASCO"])
    }
    return jsonify(resultado)


@app.route("/generar")
def generar():
    fecha = request.args.get("fecha", date.today().strftime("%Y-%m-%d")).strip()

    print(f"[DEBUG] /generar llamado: fecha={fecha}")

    with tempfile.NamedTemporaryFile(
            suffix=".xlsx", delete=False, prefix="instalaciones_") as tmp:
        output_path = tmp.name

    cmd = [sys.executable, str(SCRIPT_PY), "--output", output_path, "--fecha", fecha]

    try:
        result = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
        print("[STDOUT]", result.stdout)
        if result.stderr:
            print("[STDERR]", result.stderr)

        if result.returncode != 0:
            return jsonify({"error": result.stderr or result.stdout}), 500
        if not os.path.exists(output_path) or os.path.getsize(output_path) == 0:
            return jsonify({"error": "Archivo Excel no generado"}), 500

        with open(output_path, "rb") as f:
            data = f.read()
        os.unlink(output_path)

        from datetime import datetime
        ts = datetime.now().strftime("%Y%m%d_%H%M")
        return send_file(
            io.BytesIO(data),
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            download_name=f"instalaciones_android_tv_{ts}.xlsx"
        )
    except subprocess.TimeoutExpired:
        return jsonify({"error": "Timeout (60s)"}), 504
    except Exception as e:
        return jsonify({"error": str(e)}), 500
    finally:
        if os.path.exists(output_path):
            try:
                os.unlink(output_path)
            except Exception:
                pass


if __name__ == "__main__":
    print("=" * 55)
    print("  Servidor Flask – Generador Excel Android TV")
    print("  Hoja1: Instalaciones Android TV (tabla pivot)")
    print("  Hoja2: Datos Raw (datos filtrados)")
    print("=" * 55)
    print(f"  URL: http://localhost:5050")
    print("  Ctrl+C para detener\n")
    app.run(host="0.0.0.0", port=5050, debug=True)