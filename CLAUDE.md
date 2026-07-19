# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Qué hace este proyecto

Sistema de liquidación de sueldos. Recibe un PDF con el reporte de horarios de un empleado (entrada, salida, horas trabajadas por día), lo lee con un LLM de visión, calcula horas extras y nocturnas, y genera un Excel descargable con el detalle de la liquidación.

Se usa localmente: el usuario corre `python3 app.py` y accede a `http://localhost:5000`.

## Cómo correr

```bash
# Instalar dependencias (solo la primera vez)
pip3 install -r requirements.txt

# Levantar la app web
python3 app.py
# → http://localhost:5000

# Versión CLI (alternativa sin web)
python3 main.py
```

## Arquitectura

El flujo completo es lineal: PDF → imágenes → LLM visión → LLM razonamiento → cálculos Python → Excel.

```
app.py          Flask web server. Un solo endpoint POST /procesar que recibe
                el PDF y precio_hora, orquesta el pipeline y devuelve el .xlsx.

pdf_reader.py   Dos pasos con Groq:
                1. _extract_with_vision(): convierte cada página del PDF a PNG
                   (PyMuPDF a 2x zoom), manda las imágenes al modelo de visión
                   y parsea el JSON resultante.
                2. _validate_with_reasoning(): pasa el JSON al modelo de texto
                   para corregir errores de formato antes de seguir.

calculator.py   Lógica de negocio pura (sin dependencias externas):
                - Horas extras: exceso sobre 8hs/día, sumado entre todos los días.
                - Horas nocturnas: si salio < "12:xx", esas horas desde medianoche
                  son nocturnas (los empleados entran ~18hs y salen en madrugada).
                - Horas nocturnas se pagan al 20% del precio/hora.
                - Horas extras se pagan al 100% adicional (ya están en el total).

excel_generator.py  Construye el .xlsx con openpyxl. Estructura fija de 7 columnas
                    (A-G). Primero la tabla de detalle igual al PDF, luego las filas
                    de cálculo, y al final filas en blanco para completar a mano:
                    Antigüedad, Adelantos, Extra y Total.

templates/index.html  UI vanilla JS. Drag & drop del PDF, input de precio,
                      fetch POST a /procesar, descarga automática del blob.
```

## Modelos Groq permitidos

```python
VISION_MODEL    = "qwen/qwen3.6-27b"  # lee el PDF (único modelo con visión en Groq)
REASONING_MODEL = "qwen/qwen3.6-27b"  # valida el JSON
```

Otros modelos permitidos en la organización: `llama-3.1-8b-instant`, `whisper-large-v3-turbo`.

Nota: `meta-llama/llama-4-scout-17b-16e-instruct` (modelo de visión anterior) y `llama-3.3-70b-versatile` (modelo de razonamiento anterior) fueron dados de baja por Groq. `qwen/qwen3.6-27b` es, al momento de esta nota, el único modelo con soporte de visión disponible en Groq y se usa también para el paso de razonamiento.

## Estructura del JSON interno

`extract_data_from_pdf()` devuelve siempre este formato:

```json
{
  "nombre": "NOMBRE EN MAYÚSCULAS",
  "periodo": "Desde abr. 15 / 2026 ...",
  "registros": [
    {
      "dia": "lu.",
      "fecha": "abr. 20, 2026",
      "entro": "18:19:38",
      "salio": "02:12:56",
      "comentarios": null,
      "horas_trabajadas": "007:53:18"
    }
  ],
  "total_horas": "066:58:51"
}
```

Cuando hay "Faltó Marcación", `salio`, `entro` o `horas_trabajadas` vienen como `null`. Las filas con `horas_trabajadas: null` se ignoran en todos los cálculos.

## Reglas de negocio clave

- **Horas extras**: `max(0, horas_trabajadas_dia - 8)` por día. Se suman. Se pagan × precio_hora (el empleado ya cobra esas horas en el total, esto es el adicional).
- **Horas nocturnas**: si `int(salio.split(":")[0]) < 12` → todas esas horas desde medianoche son nocturnas. Se pagan × `precio_hora * 0.20`.
- El Excel deja en blanco (para completar a mano) Antigüedad, Adelantos, Extra y Total final.

## Variables de entorno

Solo una: `GROQ_API_KEY` en `.env`. El `.gitignore` ya la excluye.

## Compilar el .exe de Windows

No se puede generar el `.exe` desde macOS/Linux (PyInstaller no compila cruzado). El build corre en un runner de Windows vía GitHub Actions:

- `procesar_sueldos.spec` — spec de PyInstaller (modo onefile). Empaqueta `templates/` dentro del exe.
- `.github/workflows/build-windows-exe.yml` — corre en cada push a `main` (o manual con "Run workflow"), instala `requirements.txt` + `pyinstaller`, compila con el spec, y sube `dist/LiquidacionDeSueldos.exe` como artifact descargable desde la pestaña Actions del repo.
- El `.exe` NO trae el `GROQ_API_KEY` embebido: hay que dejar un archivo `.env` (ver `.env.example`) al lado del `.exe` antes de ejecutarlo.
- `app.py` detecta si corre "frozen" (`sys.frozen`) para: (1) buscar el `.env` junto al `.exe` en vez de en la carpeta temporal de extracción, y (2) resolver `templates/` desde `sys._MEIPASS`.
