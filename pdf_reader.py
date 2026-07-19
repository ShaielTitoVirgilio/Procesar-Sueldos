import fitz  # PyMuPDF
import base64
import json
import os
from groq import Groq
from dotenv import load_dotenv

load_dotenv()

VISION_MODEL = "qwen/qwen3.6-27b"
REASONING_MODEL = "qwen/qwen3.6-27b"

# Fallback embebido: así el .exe funciona sin necesitar un .env al lado.
# Si existe GROQ_API_KEY en el entorno o en un .env, esa tiene prioridad.
_DEFAULT_API_KEY = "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"


def _pdf_to_base64_images(pdf_path: str) -> list[str]:
    doc = fitz.open(pdf_path)
    images = []
    for page in doc:
        mat = fitz.Matrix(2.0, 2.0)
        pix = page.get_pixmap(matrix=mat)
        images.append(base64.b64encode(pix.tobytes("png")).decode("utf-8"))
    doc.close()
    return images


def _clean_json(raw: str) -> str:
    raw = raw or ""
    if "</think>" in raw:
        raw = raw.split("</think>", 1)[1]
    if "```" in raw:
        parts = raw.split("```")
        raw = parts[1] if len(parts) > 1 else parts[0]
        if raw.startswith("json"):
            raw = raw[4:]
    return raw.strip()


def _extract_with_vision(pdf_path: str, client: Groq) -> dict:
    images_b64 = _pdf_to_base64_images(pdf_path)

    content = [
        {
            "type": "text",
            "text": (
                "Eres un asistente especializado en leer reportes de horarios de empleados.\n"
                "Analiza esta imagen y extrae TODA la información en el siguiente formato JSON exacto:\n"
                "{\n"
                '  "nombre": "NOMBRE DEL EMPLEADO en mayúsculas",\n'
                '  "periodo": "descripción del período como aparece en el documento",\n'
                '  "registros": [\n'
                "    {\n"
                '      "dia": "abreviatura (lu./ma./mi./ju./vi./sá./do.)",\n'
                '      "fecha": "fecha completa como aparece",\n'
                '      "entro": "HH:MM:SS o null si falta marcación o no hay dato",\n'
                '      "salio": "HH:MM:SS o null si falta marcación o no hay dato",\n'
                '      "comentarios": "texto de comentarios como Faltó Marcación, o null",\n'
                '      "horas_trabajadas": "HHH:MM:SS o null si no hay horas registradas"\n'
                "    }\n"
                "  ],\n"
                '  "total_horas": "HHH:MM:SS"\n'
                "}\n\n"
                "REGLAS IMPORTANTES:\n"
                "- Si dice 'Faltó Marcación' en Salió: salio=null, horas_trabajadas=null\n"
                "- Si dice 'Faltó Marcación' en Entró: entro=null, horas_trabajadas=null\n"
                "- Copia los tiempos EXACTAMENTE como aparecen\n"
                "- Devuelve SOLO el JSON, sin texto adicional ni bloques de código"
            ),
        }
    ]

    for img_b64 in images_b64:
        content.append(
            {
                "type": "image_url",
                "image_url": {"url": f"data:image/png;base64,{img_b64}"},
            }
        )

    response = client.chat.completions.create(
        model=VISION_MODEL,
        messages=[{"role": "user", "content": content}],
        temperature=0,
        max_tokens=4000,
        response_format={"type": "json_object"},
        reasoning_effort="none",
    )

    return json.loads(_clean_json(response.choices[0].message.content))


def _validate_with_reasoning(data: dict, client: Groq) -> dict:
    prompt = (
        "Eres un asistente de liquidación de sueldos. Revisá estos datos extraídos de un reporte "
        "de horarios y corregí cualquier error obvio (tiempos mal formateados, campos faltantes, etc.).\n\n"
        f"Datos:\n{json.dumps(data, ensure_ascii=False, indent=2)}\n\n"
        "Verificá que:\n"
        "1. Los tiempos estén en formato HH:MM:SS\n"
        "2. Registros con 'Faltó Marcación' tengan null en entro/salio/horas_trabajadas según corresponda\n"
        "3. El nombre esté en mayúsculas\n"
        "4. total_horas esté en formato HHH:MM:SS\n\n"
        "Devuelve SOLO el JSON corregido, sin texto adicional."
    )

    response = client.chat.completions.create(
        model=REASONING_MODEL,
        messages=[
            {
                "role": "system",
                "content": "Eres un validador de datos de horarios. Devuelves SOLO JSON.",
            },
            {"role": "user", "content": prompt},
        ],
        temperature=0,
        max_tokens=4000,
        response_format={"type": "json_object"},
        reasoning_effort="none",
    )

    return json.loads(_clean_json(response.choices[0].message.content))


def extract_data_from_pdf(pdf_path: str) -> dict:
    client = Groq(api_key=os.getenv("GROQ_API_KEY", _DEFAULT_API_KEY))

    print("  → Leyendo PDF con modelo de visión...")
    data = _extract_with_vision(pdf_path, client)

    print("  → Validando datos con modelo de razonamiento...")
    data = _validate_with_reasoning(data, client)

    return data
