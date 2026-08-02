"""
Generación del Excel de liquidación.

Una fila por TURNO (jornada continua), con fecha y hora completas de entrada y
de salida. Así una jornada que cruza la medianoche se lee de un vistazo y no
hay forma de confundir cuál es la entrada y cuál la salida.

Las horas se escriben como VALORES DE TIEMPO de Excel (fracción de día) con
formato `[h]:mm`, no como texto. Así la columna suma de verdad: la fila de
totales es un `=SUM()` real y siempre cierra con lo que se ve arriba. Todos los
importes son fórmulas encadenadas, así que si se corrige un dato el total se
recalcula solo.

Los turnos con marcaciones rotas van en una tabla aparte, en rojo, con una
columna para completar a mano las horas que correspondan. Esa columna entra en
el total con una fórmula, así el Excel se termina de liquidar solo.
"""

from __future__ import annotations

import os
import re

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

from calculator import format_hours_seconds
from shifts import MAX_HORAS_TURNO

# ── Paleta ──────────────────────────────────────────────────────────────────
AZUL_OSCURO = "1F4E79"
AZUL_CLARO = "BDD7EE"
AZUL_FILA = "EDF2F8"
VERDE_OSCURO = "2E7D32"
VERDE_CLARO = "E8F5E9"
NARANJA_OSCURO = "E65100"
NARANJA_CLARO = "FFFDE7"
ROJO_OSCURO = "B71C1C"
ROJO_CLARO = "FBE9E7"
ROJO_ALERTA = "FFCDD2"
VIOLETA_OSCURO = "6A1B9A"
VIOLETA_CLARO = "F3E5F5"
GRIS_OSCURO = "455A64"
GRIS_CLARO = "F5F5F5"
GRIS_TEXTO = "777777"
BLANCO = "FFFFFF"

# `[h]` acumula más de 24hs en vez de dar la vuelta. Se muestran los segundos,
# igual que el reporte original, para que sumar a mano lo que se ve dé exacto.
FMT_HORAS = "[h]:mm:ss"
# Igual, pero muestra un guion cuando el valor es cero.
FMT_HORAS_OPC = '[h]:mm:ss;[h]:mm:ss;"—"'
FMT_MONEDA = '"$" #,##0.00'
FMT_FECHA_HORA = "DD/MM/YYYY  HH:MM:SS"
# Para las celdas que completa el liquidador: si escribe solo la hora, Excel
# guarda una fracción de día (menor a 1) y con un formato de fecha eso se ve
# como "00/01/1900". La condición [<1] hace que en ese caso muestre solo la
# hora, y que siga mostrando la fecha completa si la escribe entera.
FMT_FECHA_HORA_EDITABLE = "[<1]HH:MM:SS;DD/MM/YYYY  HH:MM:SS"

COLUMNAS = 7  # A..G
UN_MINUTO_EN_HORAS = 1 / 60


# ── Helpers de estilo ───────────────────────────────────────────────────────

def _borde(color="BFBFBF"):
    lado = Side(style="thin", color=color)
    return Border(left=lado, right=lado, top=lado, bottom=lado)


def _fill(color):
    return PatternFill("solid", fgColor=color)


def _estilar(ws, fila, col, bg=None):
    """Aplica fondo y borde. Sirve también sobre celdas mergeadas."""
    celda = ws.cell(row=fila, column=col)
    celda.border = _borde()
    if bg:
        celda.fill = _fill(bg)


def _rango(ws, fila, col_inicio, col_fin, bg=None):
    for col in range(col_inicio, col_fin + 1):
        _estilar(ws, fila, col, bg)


def _escribir(ws, fila, col, valor, *, bold=False, size=10, color="000000",
              bg=None, h="center", italic=False, formato=None, wrap=False):
    """Escribe una celda simple (no mergeada) con estilo."""
    celda = ws.cell(row=fila, column=col, value=valor)
    celda.font = Font(bold=bold, size=size, color=color, italic=italic)
    celda.alignment = Alignment(horizontal=h, vertical="center", wrap_text=wrap)
    celda.border = _borde()
    if bg:
        celda.fill = _fill(bg)
    if formato:
        celda.number_format = formato
    return celda


def _escribir_merge(ws, fila, col_inicio, col_fin, valor, **kwargs):
    """
    Mergea un rango horizontal y escribe en la celda superior izquierda.

    En un rango mergeado solo esa celda acepta valor; a las demás hay que
    aplicarles el fondo y el borde por separado o el merge se ve cortado.
    """
    ws.merge_cells(
        start_row=fila, start_column=col_inicio, end_row=fila, end_column=col_fin
    )
    _rango(ws, fila, col_inicio, col_fin, kwargs.get("bg"))
    return _escribir(ws, fila, col_inicio, valor, **kwargs)


def _titulo_seccion(ws, fila, texto, bg):
    _escribir_merge(ws, fila, 1, COLUMNAS, texto,
                    bold=True, size=11, color=BLANCO, bg=bg, h="left")
    ws.row_dimensions[fila].height = 20
    return fila + 1


def _serial(horas: float) -> float:
    """
    Horas decimales → fracción de día, que es como Excel guarda el tiempo.

    Se redondea al segundo para que el valor guardado sea exactamente el que se
    muestra: así sumar a mano la columna da el mismo número que el `=SUM()`.
    """
    return round((horas or 0.0) * 3600) / 3600 / 24


def _serial_opcional(horas: float) -> float:
    """
    Como _serial. Existe aparte porque estas columnas usan un formato que
    muestra un guion cuando el valor es exactamente cero; no se redondea nada
    hacia cero, así la suma de la columna sigue cerrando al segundo.
    """
    return _serial(horas)


def _fmt_momento(momento) -> str:
    """datetime → '01/06/2026 18:32:20'. None → aviso de marcación faltante."""
    if momento is None:
        return "— sin marcar —"
    return momento.strftime("%d/%m/%Y  %H:%M:%S")


# ── Secciones ───────────────────────────────────────────────────────────────

def _seccion_cabecera(ws, fila, data, calculo, precio_hora):
    """Devuelve (fila_siguiente, celda_con_el_valor_hora)."""
    _escribir_merge(ws, fila, 1, COLUMNAS, f"LIQUIDACIÓN — {data['nombre']}",
                    bold=True, size=14, color=BLANCO, bg=AZUL_OSCURO, h="left")
    ws.row_dimensions[fila].height = 26
    fila += 1

    _escribir_merge(ws, fila, 1, COLUMNAS,
                    f"Período: {data.get('periodo') or 's/d'}",
                    size=9, color="595959", bg=GRIS_CLARO, h="left")
    fila += 1

    # Control de lectura: lo liquidado más lo excluido tiene que dar el total
    # que declara el propio reporte. Si no da, se leyó algo mal.
    if calculo.get("concilia"):
        _escribir_merge(ws, fila, 1, COLUMNAS,
                        "Las horas leídas coinciden exactamente con el total de "
                        "horas del reporte, nada que revisar",
                        size=9, bold=True, color=VERDE_OSCURO, bg=VERDE_CLARO,
                        h="left")
    else:
        _escribir_merge(ws, fila, 1, COLUMNAS,
                        "⚠ Las horas leídas no coinciden con el total del reporte "
                        "— revisá el PDF",
                        size=10, bold=True, color=ROJO_OSCURO, bg=ROJO_ALERTA,
                        h="left")
    ws.row_dimensions[fila].height = 20
    fila += 1

    # El valor hora vive en la hoja, no en el código: cada empleado cobra lo
    # suyo y cambiarlo acá recalcula toda la liquidación de esta pestaña.
    ws.row_dimensions[fila].height = 24
    _escribir_merge(ws, fila, 1, 3, "VALOR POR HORA DE ESTE EMPLEADO",
                    bold=True, size=11, color=BLANCO, bg=VIOLETA_OSCURO, h="left")
    _escribir(ws, fila, 4, precio_hora, bold=True, size=11, color=VIOLETA_OSCURO,
              bg=BLANCO, formato=FMT_MONEDA)
    _escribir_merge(ws, fila, 5, COLUMNAS,
                    "cambiá este número y se recalcula toda la hoja",
                    size=9, italic=True, color=GRIS_TEXTO, bg=VIOLETA_CLARO,
                    h="left")

    return fila + 2, f"$D${fila}"


def _seccion_turnos(ws, fila, validos):
    """Devuelve (fila_siguiente, {concepto: celda_con_el_total})."""
    fila = _titulo_seccion(
        ws, fila,
        f"JORNADAS TRABAJADAS  ({len(validos)} turnos que entran en la liquidación)",
        VERDE_OSCURO,
    )

    for col, titulo in enumerate([
        "Día", "ENTRADA (fecha y hora)", "SALIDA (fecha y hora)",
        "Horas", "Extras", "Nocturnas", "Observaciones",
    ], 1):
        _escribir(ws, fila, col, titulo, bold=True, color=BLANCO,
                  bg=AZUL_OSCURO, wrap=True)
    ws.row_dimensions[fila].height = 28
    fila_encabezado = fila
    fila += 1

    primera = fila
    for indice, turno in enumerate(validos):
        bg = BLANCO if indice % 2 == 0 else AZUL_FILA
        cruza = turno["inicio"].date() != turno["fin"].date()
        nota = " / ".join(filter(None, [
            "cruza medianoche" if cruza else None,
            turno.get("comentarios"),
        ]))
        extras = _serial_opcional(turno["extras"])
        nocturnas = _serial_opcional(turno["nocturnas"])

        _escribir(ws, fila, 1, turno["dia_jornada"], bg=bg)
        _escribir(ws, fila, 2, _fmt_momento(turno["inicio"]), bg=bg)
        _escribir(ws, fila, 3, _fmt_momento(turno["fin"]), bg=bg)
        _escribir(ws, fila, 4, _serial(turno["horas"]), bold=True, bg=bg,
                  formato=FMT_HORAS)
        _escribir(ws, fila, 5, extras, bg=bg, bold=extras > 0,
                  color=NARANJA_OSCURO if extras else "AAAAAA",
                  formato=FMT_HORAS_OPC)
        _escribir(ws, fila, 6, nocturnas, bg=bg,
                  color=ROJO_OSCURO if nocturnas else "AAAAAA",
                  formato=FMT_HORAS_OPC)
        _escribir(ws, fila, 7, nota, bg=bg, h="left", size=9, color="595959")
        fila += 1
    ultima = fila - 1

    _escribir(ws, fila, 1, "", bg=VERDE_OSCURO)
    _escribir_merge(ws, fila, 2, 3, "TOTALES",
                    bold=True, color=BLANCO, bg=VERDE_OSCURO, h="right")
    totales = {}
    for col, clave in ((4, "horas"), (5, "extras"), (6, "nocturnas")):
        letra = get_column_letter(col)
        valor = f"=SUM({letra}{primera}:{letra}{ultima})" if validos else 0
        _escribir(ws, fila, col, valor, bold=True, color=BLANCO,
                  bg=VERDE_OSCURO, formato=FMT_HORAS)
        totales[clave] = f"{letra}{fila}"
    _escribir(ws, fila, 7, "", bg=VERDE_OSCURO)
    ws.row_dimensions[fila].height = 20

    ws.print_title_rows = f"{fila_encabezado}:{fila_encabezado}"
    return fila + 2, totales


def _formulas_anomalia(turno, r):
    """
    Fórmulas de una fila de marcación incompleta.

    La clave es MOD(salida - entrada, 1): devuelve el tiempo transcurrido
    tratando la diferencia como menor a 24hs. Gracias a eso alcanza con que se
    escriba SOLO LA HORA en la celda que falta —el día sale solo— y también
    funciona si se escribe la fecha y hora completas.

    Con la duración ya resuelta se reconstruye el inicio real del turno, y de
    ahí salen las extras y las nocturnas con el mismo criterio que la tabla de
    arriba: lo que pasa de 8hs, y el solape con la franja 00:00–06:30.
    """
    if turno["inicio"] is not None and turno["fin"] is not None:
        # El reloj registró las dos marcas pero la jornada no cierra. La marca
        # queda a la vista para poder corregirla, pero la fila NO suma nada
        # mientras el lapso siga siendo imposible: recién cuando se corrige y
        # baja de MAX_HORAS_TURNO empieza a contar sola.
        horas = (
            f'=IF(OR(B{r}="",C{r}=""),"",'
            f'IF(C{r}-B{r}>{MAX_HORAS_TURNO:g}/24,"",MOD(C{r}-B{r},1)))'
        )
    else:
        horas = f'=IF(OR(B{r}="",C{r}=""),"",MOD(C{r}-B{r},1))'

    if turno["inicio"] is None and turno["fin"] is not None:
        # Falta la entrada: el inicio se deduce restando la duración a la salida.
        ini = f"(C{r}-D{r})"
    elif turno["inicio"] is not None:
        # La entrada es un dato real del reloj.
        ini = f"B{r}"
    else:
        # No hay ninguna marca: se ancla al día de la jornada.
        d = turno["fecha_jornada"]
        ini = f"(DATE({d.year},{d.month},{d.day})+MOD(B{r},1))"

    extras = f'=IF(D{r}="","",MAX(0,D{r}-8/24))'
    nocturnas = (
        f'=IF(D{r}="","",'
        f"MAX(0,MIN({ini}+D{r},INT({ini})+6.5/24)-{ini})"
        f"+MAX(0,MIN({ini}+D{r},INT({ini})+1+6.5/24)-MAX({ini},INT({ini})+1)))"
    )
    return horas, extras, nocturnas


def _seccion_anomalias(ws, fila, anomalos):
    """Devuelve (fila_siguiente, {concepto: celda_con_el_total}) o (fila, None)."""
    if not anomalos:
        return fila, None

    fila = _titulo_seccion(
        ws, fila, f"MARCACIONES INCOMPLETAS  ({len(anomalos)})", ROJO_OSCURO,
    )

    _escribir_merge(ws, fila, 1, COLUMNAS,
                    "Formato de horas:  01:17   (hora:minutos). El día lo calcula solo.",
                    size=9, italic=True, color=ROJO_OSCURO, bg=ROJO_CLARO, h="left")
    fila += 1

    for col, titulo in enumerate([
        "Día", "ENTRADA (fecha y hora)", "SALIDA (fecha y hora)",
        "Horas", "Extras", "Nocturnas", "Motivo",
    ], 1):
        _escribir(ws, fila, col, titulo, bold=True, color=BLANCO,
                  bg=ROJO_OSCURO, wrap=True)
    ws.row_dimensions[fila].height = 28
    fila += 1

    primera = fila
    for turno in anomalos:
        # Se deja editable la marca dudosa: la que falta, o la salida cuando
        # están las dos pero la jornada no cierra. La marca que el reloj sí
        # registró NO se borra aunque sea la sospechosa: se muestra tal cual
        # para poder corregirla sobre el dato original.
        entrada_editable = turno["inicio"] is None
        salida_editable = not entrada_editable

        _escribir(ws, fila, 1, turno["dia_jornada"], bg=ROJO_CLARO)
        _escribir(ws, fila, 2, turno["inicio"],
                  bg=BLANCO if entrada_editable else ROJO_CLARO,
                  formato=FMT_FECHA_HORA_EDITABLE if entrada_editable
                  else FMT_FECHA_HORA)
        _escribir(ws, fila, 3, turno["fin"],
                  bg=BLANCO if salida_editable else ROJO_CLARO,
                  formato=FMT_FECHA_HORA_EDITABLE if salida_editable
                  else FMT_FECHA_HORA)

        horas, extras, nocturnas = _formulas_anomalia(turno, fila)
        _escribir(ws, fila, 4, horas, bold=True, bg=VERDE_CLARO, formato=FMT_HORAS)
        _escribir(ws, fila, 5, extras, bg=VERDE_CLARO, color=NARANJA_OSCURO,
                  formato=FMT_HORAS_OPC)
        _escribir(ws, fila, 6, nocturnas, bg=VERDE_CLARO, color=ROJO_OSCURO,
                  formato=FMT_HORAS_OPC)

        _escribir(ws, fila, 7, turno["motivo"], bg=ROJO_CLARO, h="left",
                  size=9, color=ROJO_OSCURO, wrap=True)
        fila += 1
    ultima = fila - 1

    _escribir(ws, fila, 1, "", bg=ROJO_OSCURO)
    _escribir_merge(ws, fila, 2, 3, "TOTALES COMPLETADOS A MANO",
                    bold=True, color=BLANCO, bg=ROJO_OSCURO, h="right")
    totales = {}
    for col, clave in ((4, "horas"), (5, "extras"), (6, "nocturnas")):
        letra = get_column_letter(col)
        _escribir(ws, fila, col, f"=SUM({letra}{primera}:{letra}{ultima})",
                  bold=True, color=BLANCO, bg=ROJO_OSCURO, formato=FMT_HORAS)
        totales[clave] = f"{letra}{fila}"
    _escribir(ws, fila, 7, "", bg=ROJO_OSCURO)
    ws.row_dimensions[fila].height = 20
    return fila + 2, totales


def _fila_concepto(ws, fila, etiqueta, celdas_horas, celda_precio, factor,
                   bg_claro, bg_oscuro):
    """
    Una línea del cálculo: etiqueta | horas | tarifa | importe.

    `celdas_horas` son las celdas de total a sumar: la de la tabla de jornadas
    y, si hay, la de las marcaciones completadas a mano. `factor` es 1 para las
    horas comunes y extras, y 0.2 para las nocturnas.
    """
    ws.row_dimensions[fila].height = 22
    _escribir_merge(ws, fila, 1, 3, etiqueta,
                    bold=True, color=BLANCO, bg=bg_oscuro, h="left")
    _escribir(ws, fila, 4, "=" + "+".join(celdas_horas), bold=True, bg=bg_claro,
              formato=FMT_HORAS)

    # La tarifa se muestra con una fórmula para que siga al valor hora.
    tarifa = celda_precio if factor == 1 else f"{celda_precio}*{factor}"
    sufijo = "" if factor == 1 else f" ({factor:.0%})"
    _escribir_merge(ws, fila, 5, 6,
                    f'="×  "&TEXT({tarifa},"$ #,##0.00")&" / hr{sufijo}"',
                    bg=bg_claro, size=9)

    # D es tiempo de Excel (fracción de día): ×24 lo pasa a horas.
    _escribir(ws, fila, 7, f"=D{fila}*24*{tarifa}", bold=True, color=bg_oscuro,
              bg=bg_claro, h="right", formato=FMT_MONEDA)
    return f"G{fila}"


def _seccion_calculo(ws, fila, calculo, totales, totales_mano, celda_precio):
    """Devuelve (fila_siguiente, lista_de_celdas_de_importe)."""
    fila = _titulo_seccion(ws, fila, "CÁLCULO", AZUL_OSCURO)

    def fuentes(clave):
        # Las jornadas completadas a mano entran en el mismo total que las
        # que vinieron bien del reloj, con extras y nocturnas incluidas.
        if totales_mano:
            return [totales[clave], totales_mano[clave]]
        return [totales[clave]]

    conceptos = [
        ("HORAS TRABAJADAS", "horas", 1, VERDE_CLARO, VERDE_OSCURO),
        ("HORAS EXTRAS", "extras", 1, NARANJA_CLARO, NARANJA_OSCURO),
        ("HORAS NOCTURNAS", "nocturnas", calculo["porcentaje_nocturno"],
         ROJO_CLARO, ROJO_OSCURO),
    ]

    celdas = []
    for etiqueta, clave, factor, bg_claro, bg_oscuro in conceptos:
        celdas.append(_fila_concepto(ws, fila, etiqueta, fuentes(clave),
                                     celda_precio, factor, bg_claro, bg_oscuro))
        fila += 1

    # Subtotal de lo que calcula el sistema, antes de los ajustes manuales.
    ws.row_dimensions[fila].height = 24
    _escribir_merge(ws, fila, 1, 6, "SUBTOTAL (horas trabajadas, extras y nocturnas)",
                    bold=True, size=11, color=BLANCO, bg=AZUL_OSCURO, h="right")
    _escribir(ws, fila, 7, "=SUM(" + ",".join(celdas) + ")",
              bold=True, size=11, color=AZUL_OSCURO, bg=AZUL_CLARO,
              h="right", formato=FMT_MONEDA)

    return fila + 2, celdas


def _seccion_ajustes(ws, fila):
    """Devuelve (fila_siguiente, [(celda, signo), ...])."""
    fila = _titulo_seccion(ws, fila, "AJUSTES (completar a mano)", GRIS_OSCURO)

    _escribir_merge(ws, fila, 1, 6, "Concepto", bold=True, size=9,
                    color=BLANCO, bg=GRIS_OSCURO, h="left")
    _escribir(ws, fila, 7, "Importe", bold=True, size=9, color=BLANCO,
              bg=GRIS_OSCURO)
    fila += 1

    ajustes = [
        ("POR ANTIGÜEDAD", "D6EAF8", 1),
        ("EXTRA", "D5F5E3", 1),
        ("ADELANTOS (se resta del total)", "FADBD8", -1),
    ]

    celdas = []
    for etiqueta, bg, signo in ajustes:
        ws.row_dimensions[fila].height = 22
        _escribir_merge(ws, fila, 1, 3, etiqueta, bold=True, bg=GRIS_CLARO, h="left")
        _escribir_merge(ws, fila, 4, 6, "escribí el importe acá →",
                        bg=bg, size=8, italic=True, color=GRIS_TEXTO, h="right")
        _escribir(ws, fila, 7, None, bg=BLANCO, bold=True, h="right",
                  formato=FMT_MONEDA)
        celdas.append((f"G{fila}", signo))
        fila += 1

    return fila + 1, celdas


def _seccion_total(ws, fila):
    """El total final se completa a mano: el subtotal ya está más arriba."""
    ws.row_dimensions[fila].height = 30
    _escribir_merge(ws, fila, 1, 4, "TOTAL A PAGAR",
                    bold=True, size=13, color=BLANCO, bg=AZUL_OSCURO, h="left")
    _escribir_merge(ws, fila, 5, COLUMNAS, None,
                    bold=True, size=13, color=AZUL_OSCURO, bg=BLANCO,
                    h="right", formato=FMT_MONEDA)
    return fila + 2


def _nombre_archivo(nombres: list) -> str:
    """Windows rechaza \\ / : * ? " < > | en los nombres de archivo."""
    if len(nombres) == 1:
        limpio = re.sub(r'[\\/:*?"<>|]+', "-", nombres[0])
        limpio = limpio.replace(" ", "_").strip("._")
        return f"Liquidacion_{limpio or 'SIN_NOMBRE'}.xlsx"
    return f"Liquidaciones_{len(nombres)}_empleados.xlsx"


def _nombre_hoja(nombre: str, usados: set) -> str:
    """
    Excel limita los nombres de pestaña a 31 caracteres y prohíbe [ ] : * ? / \\.
    Además no pueden repetirse, y dos empleados pueden llamarse igual.
    """
    limpio = re.sub(r"[\[\]:*?/\\]+", "-", nombre).strip()[:31] or "EMPLEADO"
    candidato, n = limpio, 2
    while candidato.lower() in usados:
        sufijo = f" ({n})"
        candidato = limpio[: 31 - len(sufijo)] + sufijo
        n += 1
    usados.add(candidato.lower())
    return candidato


def _escribir_hoja(ws, data, turnos, calculo, precio_hora):
    """Vuelca la liquidación de un empleado en una hoja ya creada."""
    for col, ancho in enumerate([7, 21, 21, 13, 14, 13, 32], 1):
        ws.column_dimensions[get_column_letter(col)].width = ancho

    validos = [t for t in turnos if t["valido"]]
    anomalos = [t for t in turnos if not t["valido"]]

    fila, celda_precio = _seccion_cabecera(ws, 1, data, calculo, precio_hora)
    fila, totales = _seccion_turnos(ws, fila, validos)
    fila, totales_mano = _seccion_anomalias(ws, fila, anomalos)
    fila, _ = _seccion_calculo(ws, fila, calculo, totales, totales_mano,
                               celda_precio)
    fila, _ = _seccion_ajustes(ws, fila)
    _seccion_total(ws, fila)

    # Deja fijos el encabezado de la hoja y el de la tabla de jornadas.
    ws.freeze_panes = "A8"

    # Que entre en una hoja de ancho al imprimir.
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)


# ── Generador principal ─────────────────────────────────────────────────────

def generate_excel(liquidaciones: list, output_dir: str) -> str:
    """
    Arma un libro con UNA PESTAÑA POR EMPLEADO.

    `liquidaciones` es una lista de tuplas (data, turnos, calculo), en el orden
    en que van a aparecer las pestañas. Un reporte de una sola persona genera
    un libro de una sola hoja, con la misma estructura.
    """
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    usados = set()
    for data, turnos, calculo in liquidaciones:
        ws = wb.create_sheet(_nombre_hoja(data["nombre"], usados))
        _escribir_hoja(ws, data, turnos, calculo, calculo["precio_hora"])

    nombres = [d["nombre"] for d, _, _ in liquidaciones]
    ruta = os.path.join(output_dir, _nombre_archivo(nombres))
    wb.save(ruta)
    return ruta
