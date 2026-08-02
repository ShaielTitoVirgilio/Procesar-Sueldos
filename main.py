import math
import os
import sys

from pdf_parser import PDFSinTextoError, ReporteInvalidoError, parse_empleados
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
        empleados = parse_empleados(pdf_path)
    except (PDFSinTextoError, ReporteInvalidoError) as e:
        print(f"\n✗ {e}")
        sys.exit(1)

    todos = [(data, construir_turnos(data["marcaciones"])) for data in empleados]

    # ── 3. Mostrar resumen extraído ────────────────────────────
    print()
    print(SEPARATOR)
    print(f"  Período  : {empleados[0]['periodo']}")
    print(f"  Empleados: {len(empleados)}")
    print(SEPARATOR)
    for data, turnos in todos:
        anomalos = [t for t in turnos if not t["valido"]]
        print(f"  {data['nombre']:<22} {len(turnos) - len(anomalos):>3} completos, "
              f"{len(anomalos):>3} incompletos")
    print(SEPARATOR)
    print()

    # ── 4. Valor por hora ──────────────────────────────────────
    print("Este valor queda cargado en todas las pestañas; después podés")
    print("ajustarlo empleado por empleado dentro del Excel.")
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
    liquidaciones = [
        (data, turnos, calcular_liquidacion(data, turnos, precio_hora))
        for data, turnos in todos
    ]

    print()
    print(SEPARATOR)
    print(f"  {'EMPLEADO':<22} {'HORAS':>8} {'EXTRAS':>8} {'NOCT.':>8} {'SUBTOTAL':>13}")
    print(SEPARATOR)
    for data, _, calculo in liquidaciones:
        print(
            f"  {data['nombre'][:21]:<22} {format_hours(calculo['total_horas']):>8} "
            f"{format_hours(calculo['horas_extras']):>8} "
            f"{format_hours(calculo['horas_nocturnas']):>8} "
            f"${calculo['subtotal']:>12,.2f}"
        )
    print(SEPARATOR)
    print("  (Antigüedad, adelantos y extra se completan a mano en el Excel)")
    incompletas = sum(c["turnos_anomalos"] for _, _, c in liquidaciones)
    if incompletas:
        print(f"  ⚠ {incompletas} jornadas incompletas quedaron fuera de estos totales.")
    print(SEPARATOR)

    # ── 6. Generar Excel ───────────────────────────────────────
    print()
    output_dir = os.path.dirname(os.path.abspath(pdf_path))
    filepath = generate_excel(liquidaciones, output_dir)

    print(f"✓ Excel generado en: {filepath}")
    print()


if __name__ == "__main__":
    main()
