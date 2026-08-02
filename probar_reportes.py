"""
Prueba el pipeline completo contra reportes reales y muestra la conciliación.

Uso:
    python3 probar_reportes.py <carpeta_salida> <reporte.pdf> [reporte.pdf ...]
"""

import os
import sys

from calculator import calcular_liquidacion, format_hours_seconds
from excel_generator import generate_excel
from pdf_parser import parse_empleados
from shifts import construir_turnos

PRECIO_HORA_PRUEBA = 250.0


def probar(pdf_path: str, output_dir: str) -> None:
    liquidaciones = []
    for data in parse_empleados(pdf_path):
        turnos = construir_turnos(data["marcaciones"])
        liquidaciones.append(
            (data, turnos, calcular_liquidacion(data, turnos, PRECIO_HORA_PRUEBA))
        )
    ruta = generate_excel(liquidaciones, output_dir)

    for data, turnos, calculo in liquidaciones:
        _informe(data, turnos, calculo, pdf_path)
    print(f"  Excel: {ruta}")
    print()


def _informe(data, turnos, calculo, pdf_path):
    anomalos = [t for t in turnos if not t["valido"]]

    print("=" * 72)
    print(f"  {data['nombre']}   ({os.path.basename(pdf_path)})")
    print("=" * 72)
    print(f"  Origen            : {data['origen']}")
    print(f"  Marcaciones       : {len(data['marcaciones'])}")
    print(f"  Turnos completos  : {calculo['turnos_validos']}")
    print(f"  Turnos incompletos: {calculo['turnos_anomalos']}")
    print("  ── Horas ──")
    print(f"  Trabajadas        : {format_hours_seconds(calculo['total_horas'])}")
    print(f"  Extras            : {format_hours_seconds(calculo['horas_extras'])}")
    print(f"  Nocturnas         : {format_hours_seconds(calculo['horas_nocturnas'])}")
    print("  ── Conciliación ──")
    print(f"  Total del reporte : {format_hours_seconds(calculo['total_reporte'])}")
    print(f"  Liquidadas        : {format_hours_seconds(calculo['total_horas'])}")
    print(f"  Excluidas         : {format_hours_seconds(calculo['horas_excluidas'])}")
    print(f"  Diferencia        : {format_hours_seconds(calculo['diferencia_reporte'])}")
    print(f"  Extras s/reporte  : {format_hours_seconds(calculo['extras_reporte'])}")
    print(f"  Subtotal          : $ {calculo['subtotal']:,.2f}")

    if anomalos:
        print("  ── Marcaciones incompletas ──")
        for turno in anomalos:
            entrada = turno["inicio"].strftime("%d/%m %H:%M:%S") if turno["inicio"] else "sin marcar   "
            salida = turno["fin"].strftime("%d/%m %H:%M:%S") if turno["fin"] else "sin marcar   "
            print(f"    {turno['dia_jornada']:<4} {entrada} → {salida}  {turno['motivo']}")


def main() -> None:
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)

    output_dir = sys.argv[1]
    os.makedirs(output_dir, exist_ok=True)

    for pdf_path in sys.argv[2:]:
        probar(pdf_path, output_dir)


if __name__ == "__main__":
    main()
