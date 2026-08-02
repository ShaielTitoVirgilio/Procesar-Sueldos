import math
import os
import shutil
import sys
import tempfile
from flask import Flask, request, render_template, jsonify, Response

from pdf_parser import PDFSinTextoError, ReporteInvalidoError, parse_empleados
from shifts import construir_turnos
from calculator import calcular_liquidacion
from excel_generator import generate_excel

if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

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
        # isfinite descarta "nan" e "inf", que pasan el chequeo de > 0 y
        # envenenarían todos los importes del Excel sin dar error.
        if not math.isfinite(precio_hora) or precio_hora <= 0:
            raise ValueError
    except ValueError:
        return jsonify({"error": "Valor por hora inválido"}), 400

    tmp_pdf = tempfile.NamedTemporaryFile(suffix=".pdf", delete=False)
    tmp_dir = tempfile.mkdtemp()

    try:
        pdf_file.save(tmp_pdf.name)
        tmp_pdf.close()

        # El PDF puede traer un empleado o el departamento entero: cada uno
        # termina en su propia pestaña del mismo libro.
        liquidaciones = []
        for data in parse_empleados(tmp_pdf.name):
            turnos = construir_turnos(data["marcaciones"])
            calculo = calcular_liquidacion(data, turnos, precio_hora)
            liquidaciones.append((data, turnos, calculo))

        xlsx_path = generate_excel(liquidaciones, tmp_dir)

        with open(xlsx_path, "rb") as f:
            xlsx_bytes = f.read()

        filename = os.path.basename(xlsx_path)
        return Response(
            xlsx_bytes,
            mimetype=(
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            ),
            headers={"Content-Disposition": f'attachment; filename="{filename}"'},
        )

    except (PDFSinTextoError, ReporteInvalidoError) as e:
        return jsonify({"error": str(e)}), 400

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


def _puerto_libre(candidatos=(5001, 5050, 8000, 8080, 8501)):
    """
    Primer puerto realmente disponible.

    Se evita el 5000 a propósito: en macOS el "Receptor AirPlay" escucha ahí y
    le contesta HTTP 403 al navegador, aunque Flask haya levantado bien.
    """
    import socket

    for puerto in candidatos:
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            s.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            try:
                s.bind(("127.0.0.1", puerto))
                return puerto
            except OSError:
                continue
    return 0  # que el sistema elija uno


if __name__ == "__main__":
    import threading
    import webbrowser

    PUERTO = int(os.environ.get("PORT") or _puerto_libre())
    URL = f"http://127.0.0.1:{PUERTO}"

    def abrir_navegador():
        import time
        time.sleep(1.5)
        webbrowser.open(URL)

    threading.Thread(target=abrir_navegador, daemon=True).start()
    print(f"\n  Abrí tu navegador en:  {URL}\n")
    app.run(debug=False, host="127.0.0.1", port=PUERTO)
