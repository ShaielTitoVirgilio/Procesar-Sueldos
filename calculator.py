"""
Cálculos de la liquidación, sobre turnos ya emparejados.

Reglas de negocio:
  - Se redondea solo la ENTRADA (shifts.redondear_entrada). Las horas de cada
    jornada se expresan en cuartos (7:30 son 7.5; 8:23 son 8.5) y el dinero se
    calcula sobre ese número.
  - Horas extras: lo que excede las 8hs de UNA jornada continua. Un día con
    dos turnos cortos (mediodía y noche) no genera extras aunque entre los dos
    superen las 8hs; el reporte original sí las cuenta así, por eso los totales
    pueden diferir y la conciliación lo deja a la vista.
  - Horas nocturnas: las trabajadas entre las 00:00 y las 06:30. Se pagan al
    20% del valor hora, además de las horas comunes.
  - Los turnos anómalos no entran en ningún total: se liquidan a mano.
"""

from __future__ import annotations

PORCENTAJE_NOCTURNO = 0.20


def format_hours_seconds(decimal_hours: float) -> str:
    """Horas decimales a HHH:MM:SS, para conciliar contra el reporte."""
    if decimal_hours is None:
        return "—"
    total_seconds = round(decimal_hours * 3600)
    signo = "-" if total_seconds < 0 else ""
    total_seconds = abs(total_seconds)
    h = total_seconds // 3600
    m = (total_seconds % 3600) // 60
    s = total_seconds % 60
    return f"{signo}{h:03d}:{m:02d}:{s:02d}"


def calcular_liquidacion(data: dict, turnos: list, precio_hora: float) -> dict:
    """
    Totaliza los turnos válidos y arma la conciliación contra el reporte.

    `data` es lo que devuelve el lector de PDF (incluye total_periodo y
    ext_periodo, las columnas que trae el propio reloj de fichadas).
    """
    validos = [t for t in turnos if t["valido"]]
    anomalos = [t for t in turnos if not t["valido"]]

    # Lo que se paga: suma de las horas en cuartos de cada jornada.
    total_horas = sum(t["horas_liquidadas"] for t in validos)
    horas_extras = sum(t["extras"] for t in validos)
    horas_nocturnas = sum(t["nocturnas"] for t in validos)

    # Lo que marcó el reloj, sin redondear: solo para controlar la lectura.
    horas_reloj = sum(t["horas"] for t in validos)

    # Horas que quedaron afuera y tienen duración calculable (las marcaciones
    # huérfanas no tienen duración: valen 0 y hay que reconstruirlas a mano).
    horas_excluidas = sum(t["horas"] for t in anomalos)

    # Para conciliar hay que usar las horas que el REPORTE le asignó a cada
    # turno excluido, no las que calculamos. Una salida huérfana vale 0 para
    # nosotros pero el reloj puede haberle puesto cientos de horas, y esa
    # diferencia está explicada, no es un error de lectura.
    horas_excluidas_reporte = sum(t["horas_reporte"] or 0.0 for t in anomalos)

    precio_nocturna = precio_hora * PORCENTAJE_NOCTURNO
    total_comunes = total_horas * precio_hora
    total_extras = horas_extras * precio_hora
    total_nocturnas = horas_nocturnas * precio_nocturna

    total_reporte = data.get("total_periodo")
    diferencia = None
    if total_reporte is not None:
        diferencia = total_reporte - (horas_reloj + horas_excluidas_reporte)

    # Solo cuadra si lo leído explica el total del reporte al segundo.
    concilia = diferencia is not None and abs(diferencia) < 1 / 3600

    return {
        "precio_hora": precio_hora,
        "precio_hora_nocturna": precio_nocturna,
        "porcentaje_nocturno": PORCENTAJE_NOCTURNO,

        "turnos_validos": len(validos),
        "turnos_anomalos": len(anomalos),

        "total_horas": total_horas,
        "horas_reloj": horas_reloj,
        "horas_extras": horas_extras,
        "horas_nocturnas": horas_nocturnas,

        "total_horas_comunes": total_comunes,
        "total_horas_extras": total_extras,
        "total_horas_nocturnas": total_nocturnas,
        "subtotal": total_comunes + total_extras + total_nocturnas,

        # Conciliación contra las columnas del reporte original.
        "horas_excluidas": horas_excluidas,
        "horas_excluidas_reporte": horas_excluidas_reporte,
        "total_reporte": total_reporte,
        "extras_reporte": data.get("ext_periodo"),
        "diferencia_reporte": diferencia,
        "concilia": concilia,
    }
