import math
import os
import sys

from pdf_parser import PDFSinTextoError, ReporteInvalidoError, parse_reporte
from shifts import construir_turnos
from calculator import calcular_liquidacion, format_hours
from excel_generator import generate_excel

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

    # ── 2. Leer y emparejar las marcaciones ────────────────────
    print()
    print("Procesando PDF...")
    try:
        data = parse_reporte(pdf_path)
    except (PDFSinTextoError, ReporteInvalidoError) as e:
        print(f"\n✗ {e}")
        sys.exit(1)

    turnos = construir_turnos(data["marcaciones"])
    anomalos = [t for t in turnos if not t["valido"]]

    # ── 3. Mostrar resumen extraído ────────────────────────────
    print()
    print(SEPARATOR)
    print(f"  Empleado : {data['nombre']}")
    print(f"  Período  : {data['periodo']}")
    print(f"  Turnos   : {len(turnos) - len(anomalos)} completos, {len(anomalos)} incompletos")
    print(SEPARATOR)
    if anomalos:
        print("  Marcaciones incompletas (se liquidan a mano):")
        for turno in anomalos:
            entrada = turno["inicio"].strftime("%d/%m %H:%M") if turno["inicio"] else "sin marcar"
            salida = turno["fin"].strftime("%d/%m %H:%M") if turno["fin"] else "sin marcar"
            print(f"    {turno['dia_jornada']:<4} {entrada:>14} → {salida:<14} {turno['motivo']}")
        print(SEPARATOR)
    print()

    # ── 4. Valor por hora ──────────────────────────────────────
    while True:
        try:
            raw = input("Valor por hora ($): ").strip().replace(",", ".")
            precio_hora = float(raw)
            if not math.isfinite(precio_hora) or precio_hora <= 0:
                print("  El valor debe ser un número mayor a 0.")
                continue
            break
        except ValueError:
            print("  Ingresá un número válido (ej: 1500 o 1500.50).")

    # ── 5. Calcular ────────────────────────────────────────────
    calculo = calcular_liquidacion(data, turnos, precio_hora)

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
        f"${calculo['precio_hora_nocturna']:>11,.2f}   ${calculo['total_horas_nocturnas']:>13,.2f}"
    )
    print(SEPARATOR)
    print(f"  {'SUBTOTAL (sin antigüedad/adelantos/extra)':<40}  ${calculo['subtotal']:>13,.2f}")
    print("  (Antigüedad, adelantos y extra se completan a mano en el Excel)")
    if anomalos:
        print(f"  ⚠ {len(anomalos)} jornadas incompletas quedaron fuera de estos totales.")
    print(SEPARATOR)

    # ── 6. Generar Excel ───────────────────────────────────────
    print()
    output_dir = os.path.dirname(os.path.abspath(pdf_path))
    filepath = generate_excel(data, turnos, calculo, output_dir)

    print(f"✓ Excel generado en: {filepath}")
    print()


if __name__ == "__main__":
    main()
