import os
import sys
from dotenv import load_dotenv

load_dotenv()

from pdf_reader import extract_data_from_pdf
from calculator import calculate_salary, format_hours
from pdf_generator import generate_pdf

SEPARATOR = "─" * 58


def main():
    print()
    print("=" * 58)
    print("        SISTEMA DE LIQUIDACIÓN DE SUELDOS")
    print("=" * 58)
    print()

    # ── 1. Ruta del PDF ────────────────────────────────────────
    pdf_path = input("Ruta del PDF: ").strip().strip('"').strip("'")

    if not os.path.exists(pdf_path):
        print(f"\n✗ No se encontró el archivo: {pdf_path}")
        sys.exit(1)

    # ── 2. Leer PDF con LLMs ───────────────────────────────────
    print()
    print("Procesando PDF con inteligencia artificial...")
    data = extract_data_from_pdf(pdf_path)

    # ── 3. Mostrar resumen extraído ────────────────────────────
    print()
    print(SEPARATOR)
    print(f"  Empleado : {data['nombre']}")
    print(f"  Período  : {data['periodo']}")
    print(f"  Total hs : {data['total_horas']}")
    registros_validos = [r for r in data["registros"] if r.get("horas_trabajadas")]
    print(f"  Días trabajados: {len(registros_validos)} de {len(data['registros'])} registros")
    print(SEPARATOR)
    print()

    # ── 4. Valor por hora ──────────────────────────────────────
    while True:
        try:
            raw = input("Valor por hora ($): ").strip().replace(",", ".")
            precio_hora = float(raw)
            if precio_hora <= 0:
                print("  El valor debe ser mayor a 0.")
                continue
            break
        except ValueError:
            print("  Ingresá un número válido (ej: 1500 o 1500.50).")

    # ── 5. Calcular ────────────────────────────────────────────
    calculo = calculate_salary(data, precio_hora)

    precio = calculo["precio_hora"]
    print()
    print(SEPARATOR)
    print(f"  {'CONCEPTO':<22} {'HORAS':>7}  {'PRECIO':>12}   {'TOTAL':>14}")
    print(SEPARATOR)
    print(
        f"  {'HORAS TOTALES':<22} {format_hours(calculo['total_horas']):>7}  "
        f"${precio:>11,.2f}   ${calculo['total_horas_comunes']:>13,.2f}"
    )
    print(
        f"  {'HORAS EXTRAS':<22} {format_hours(calculo['horas_extras']):>7}  "
        f"${precio:>11,.2f}   ${calculo['total_horas_extras']:>13,.2f}"
    )
    print(
        f"  {'HORAS NOCTURNAS':<22} {format_hours(calculo['horas_nocturnas']):>7}  "
        f"${precio * 0.20:>11,.2f}   ${calculo['total_horas_nocturnas']:>13,.2f}"
    )
    print(SEPARATOR)
    subtotal = (
        calculo["total_horas_comunes"]
        + calculo["total_horas_extras"]
        + calculo["total_horas_nocturnas"]
    )
    print(f"  {'SUBTOTAL (sin antigüedad/adelantos/extra)':<40}  ${subtotal:>13,.2f}")
    print(f"  (Antigüedad, adelantos y extra se completan a mano en el Excel)")
    print(SEPARATOR)

    # ── 6. Generar Excel ───────────────────────────────────────
    print()
    output_dir = os.path.dirname(os.path.abspath(pdf_path))
    filepath = generate_pdf(data, calculo, output_dir)

    print(f"✓ PDF generado en: {filepath}")
    print()


if __name__ == "__main__":
    main()
