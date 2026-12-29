"""
Emparejado de marcaciones en turnos, y detección de anomalías.

Un TURNO es una jornada continua: una marcación de entrada y la salida que
la cierra. Puede cruzar la medianoche (lo normal en esta empresa: entran ~18hs
y salen de madrugada). Como el reporte trae la fecha de cada marcación, no hay
que adivinar nada: la fecha de la salida viene explícita.

Un turno es VÁLIDO cuando tiene entrada y salida con hora, en ese orden y con
una duración razonable. Todo lo demás es una ANOMALÍA: no entra en los totales
y se lista aparte para liquidar a mano. Casi siempre es un empleado que no
marcó, o que marcó entrada cuando correspondía salida.
"""

from __future__ import annotations

from datetime import datetime, time, timedelta

# Ventana nocturna: desde medianoche hasta las 06:30.
NOCHE_INICIO = time(0, 0, 0)
NOCHE_FIN_HORAS = 6.5

# Una jornada continua más larga que esto es un error de marcación, no trabajo.
MAX_HORAS_TURNO = 16.0

# Tolerancia al comparar nuestra duración contra la del reporte.
TOLERANCIA_SEGUNDOS = 60

JORNADA_NORMAL = 8.0



# ── Motivos de anomalía ─────────────────────────────────────────────────────

MOTIVO_SIN_SALIDA = "Entrada sin salida (faltó marcación)"
MOTIVO_SIN_ENTRADA = "Salida sin entrada (faltó marcación)"
MOTIVO_INCOMPLETO = "Marcaciones incompletas (falta entrada y salida)"
MOTIVO_ORDEN_INVALIDO = "La salida no es posterior a la entrada"
MOTIVO_DEMASIADO_LARGO = f"Turno de más de {MAX_HORAS_TURNO:.0f}hs (marcación errónea)"
MOTIVO_LARGO_CONFIRMADO = (
    f"Jornada de más de {MAX_HORAS_TURNO:.0f}hs que el reloj sí computó — revisar"
)
MOTIVO_DISCREPANCIA = "Las horas calculadas no coinciden con las del reporte"
MOTIVO_SIN_DURACION = "El reporte no computó horas para esta jornada"


def _dt(marcacion) -> datetime | None:
    """Combina fecha + hora de una marcación en un datetime."""
    if marcacion is None or marcacion.get("hora") is None:
        return None
    return datetime.combine(marcacion["fecha"], marcacion["hora"])


def redondear_entrada(momento: datetime) -> datetime:
    """
    Redondea la hora de ENTRADA. La salida nunca se redondea.

    Alrededor de la hora y la media hay 5 minutos de margen (6:55 a 7:05 es
    7:00; 8:25 a 8:35 es 8:30). El resto va a la decena: 7:08 es 7:10. Los
    segundos se descartan antes, así 7:05:59 sigue siendo 7:00.

    Las fórmulas del Excel (excel_generator) aplican esta misma tabla.
    """
    momento = momento.replace(second=0, microsecond=0)
    resto = momento.minute % 30
    if resto <= 5:
        destino = 0
    elif resto <= 15:
        destino = 10
    elif resto <= 24:
        destino = 20
    else:
        destino = 30
    return momento + timedelta(minutes=destino - resto)


def a_cuartos(horas: float) -> float:
    """
    Horas en las únicas unidades que se pagan: x, x.25, x.5 o x.75, al cuarto
    más cercano (8:23 es 8.5). El punto medio exacto sube.
    """
    segundos = max(0, round(horas * 3600))
    return (segundos + 450) // 900 / 4


def horas_nocturnas_turno(inicio: datetime, fin: datetime) -> float:
    """
    Horas del turno que caen dentro de la ventana nocturna [00:00, 06:30)
    de cualquier día que el turno atraviese.

    Ej: 18:31 → 05:29 del día siguiente = 5.49hs nocturnas (00:00 a 05:29).
    Ej: 22:00 → 08:00 = 6.5hs nocturnas (00:00 a 06:30; lo posterior no cuenta).
    """
    if inicio is None or fin is None or fin <= inicio:
        return 0.0

    total = timedelta()
    dia = inicio.date()
    while datetime.combine(dia, NOCHE_INICIO) < fin:
        ventana_inicio = datetime.combine(dia, NOCHE_INICIO)
        ventana_fin = ventana_inicio + timedelta(hours=NOCHE_FIN_HORAS)
        solape = min(fin, ventana_fin) - max(inicio, ventana_inicio)
        if solape > timedelta():
            total += solape
        dia += timedelta(days=1)

    return total.total_seconds() / 3600


def _crear_turno(entrada, salida) -> dict:
    """
    Arma un turno a partir de una entrada y/o salida.

    Si a alguna de las dos le falta la hora (el reporte dice "Faltó Marcación"),
    el turno queda inválido con el motivo que corresponda.
    """
    dt_entrada = _dt(entrada)
    dt_salida = _dt(salida)

    # La jornada se imputa al día en que arrancó (no al día en que cerró,
    # que es como lo muestra el reporte original y confunde al leerlo).
    if entrada is not None:
        fecha_jornada, dia_jornada = entrada["fecha"], entrada["dia"]
    else:
        fecha_jornada, dia_jornada = salida["fecha"], salida["dia"]

    turno = {
        "fecha_jornada": fecha_jornada,
        "dia_jornada": dia_jornada,
        "inicio": dt_entrada,
        "fin": dt_salida,
        "horas": 0.0,            # exactas, para contrastar con el reporte
        "horas_liquidadas": 0.0, # entrada redondeada, en cuartos de hora
        "horas_reporte": (salida or {}).get("horas_reporte"),
        "extras": 0.0,
        "nocturnas": 0.0,
        "valido": False,
        "motivo": None,
        # dict.fromkeys deduplica sin perder el orden: si entrada y salida
        # traen el mismo comentario ("Editada"), se muestra una sola vez.
        "comentarios": " / ".join(
            dict.fromkeys(
                filter(None, [
                    (entrada or {}).get("comentarios"),
                    (salida or {}).get("comentarios"),
                ])
            )
        ) or None,
    }

    if dt_entrada is None and dt_salida is None:
        turno["motivo"] = MOTIVO_INCOMPLETO
        return turno
    if dt_entrada is None:
        turno["motivo"] = MOTIVO_SIN_ENTRADA
        return turno
    if dt_salida is None:
        turno["motivo"] = MOTIVO_SIN_SALIDA
        return turno
    if dt_salida <= dt_entrada:
        turno["motivo"] = MOTIVO_ORDEN_INVALIDO
        return turno

    horas = (dt_salida - dt_entrada).total_seconds() / 3600
    turno["horas"] = horas

    # Contraste contra la columna HHH:mm:ss del reporte. Si el reloj de
    # fichadas dice otra cosa que nuestro cálculo, algo no cierra y conviene
    # revisarlo a mano en vez de liquidar un número dudoso.
    reportadas = turno["horas_reporte"]
    coincide_con_reporte = (
        reportadas is not None
        and abs(reportadas - horas) * 3600 <= TOLERANCIA_SEGUNDOS
    )

    if horas > MAX_HORAS_TURNO:
        # Se distingue el caso en que el reloj computó esa jornada larga: sigue
        # siendo anomalía, pero es una para mirar, no una marcación rota.
        turno["motivo"] = (
            MOTIVO_LARGO_CONFIRMADO if coincide_con_reporte
            else MOTIVO_DEMASIADO_LARGO
        )
        return turno

    if reportadas is None:
        # La columna vacía es la forma que tiene el reloj de decir que esta
        # salida no cierra ninguna jornada.
        turno["motivo"] = MOTIVO_SIN_DURACION
        return turno

    if not coincide_con_reporte:
        turno["motivo"] = MOTIVO_DISCREPANCIA
        return turno

    # Lo que se paga: desde la entrada redondeada hasta la salida exacta,
    # expresado en cuartos de hora.
    inicio = redondear_entrada(dt_entrada)
    liquidadas = a_cuartos((dt_salida - inicio).total_seconds() / 3600)
    turno["horas_liquidadas"] = liquidadas
    turno["extras"] = max(0.0, liquidadas - JORNADA_NORMAL)
    turno["nocturnas"] = a_cuartos(horas_nocturnas_turno(inicio, dt_salida))
    turno["valido"] = True
    return turno


def construir_turnos(marcaciones: list) -> list:
    """
    Recorre las marcaciones en orden cronológico y las empareja en turnos.

    El reporte lista las marcaciones en orden temporal, así que alcanza con
    llevar una entrada pendiente e ir cerrándola con la siguiente salida.
    Toda marcación que queda descolgada genera un turno inválido.
    """
    turnos = []
    entrada_pendiente = None

    for marcacion in marcaciones:
        if marcacion["tipo"] == "E":
            # Una entrada nueva con otra ya abierta significa que faltó la
            # salida de la anterior.
            if entrada_pendiente is not None:
                turnos.append(_crear_turno(entrada_pendiente, None))
            entrada_pendiente = marcacion
        else:  # Salió
            # Una salida sin entrada abierta quedó huérfana: la entrada cayó
            # fuera del período o no se marcó. Típico en la primera fila.
            turnos.append(_crear_turno(entrada_pendiente, marcacion))
            entrada_pendiente = None

    # Entrada que quedó abierta al terminar el período.
    if entrada_pendiente is not None:
        turnos.append(_crear_turno(entrada_pendiente, None))

    # Se mantiene el orden del reporte, que ya es cronológico.
    return turnos
