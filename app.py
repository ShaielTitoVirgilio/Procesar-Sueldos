import os
import shutil
import sys
import tempfile
from flask import Flask, request, send_file, render_template, jsonify, Response
from dotenv import load_dotenv

# Cuando corre como .exe (PyInstaller), el .env vive junto al ejecutable,
# no en la carpeta temporal donde se descomprime el bundle (sys._MEIPASS).
if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

load_dotenv(os.path.join(BASE_DIR, ".env"))

from pdf_reader import extract_data_from_pdf
from calculator import calculate_salary
from pdf_generator import generate_pdf

# Los templates sí se empaquetan dentro del .exe (sys._MEIPASS).
TEMPLATE_DIR = os.path.join(getattr(sys, "_MEIPASS", BASE_DIR), "templates")

app = Flask(__name__, template_folder=TEMPLATE_DIR)
app.config["MAX_CONTENT_LENGTH"] = 16 * 1024 * 1024  # 16 MB


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/procesar", methods=["POST"])
def procesar():
    if "pdf" not in request.files:
        return jsonify({"error": "No se recibió ningún PDF"}), 400

    pdf_file = request.files["pdf"]
    precio_raw = request.form.get("precio_hora", "").replace(",", ".")

    try:
        precio_hora = float(precio_raw)
        if precio_hora <= 0:
            raise ValueError
    except ValueError:
        return jsonify({"error": "Valor por hora inválido"}), 400

    tmp_pdf = tempfile.NamedTemporaryFile(suffix=".pdf", delete=False)
    tmp_dir = tempfile.mkdtemp()

    try:
        pdf_file.save(tmp_pdf.name)
        tmp_pdf.close()

        data = extract_data_from_pdf(tmp_pdf.name)
        calculo = calculate_salary(data, precio_hora)
        pdf_path = generate_pdf(data, calculo, tmp_dir)

        with open(pdf_path, "rb") as f:
            pdf_bytes = f.read()

        filename = os.path.basename(pdf_path)
        return Response(
            pdf_bytes,
            mimetype="application/pdf",
            headers={"Content-Disposition": f'attachment; filename="{filename}"'},
        )

    except Exception as e:
        return jsonify({"error": str(e)}), 500

    finally:
        try:
            os.unlink(tmp_pdf.name)
        except Exception:
            pass
        try:
            shutil.rmtree(tmp_dir)
        except Exception:
            pass


if __name__ == "__main__":
    import threading
    import webbrowser

    def abrir_navegador():
        import time
        time.sleep(1.5)
        webbrowser.open("http://localhost:5000")

    threading.Thread(target=abrir_navegador, daemon=True).start()
    print("\n  Abrí tu navegador en:  http://localhost:5000\n")
    app.run(debug=False, port=5000)
