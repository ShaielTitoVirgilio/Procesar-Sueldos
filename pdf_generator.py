import os
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from calculator import format_hours

# ── Colores ─────────────────────────────────────────────────────────────────
DARK_BLUE   = colors.HexColor("#1F4E79")
LIGHT_BLUE  = colors.HexColor("#EDF2F8")
DARK_GREEN  = colors.HexColor("#2E7D32")
LIGHT_GREEN = colors.HexColor("#E8F5E9")
ORANGE      = colors.HexColor("#E65100")
LIGHT_ORANGE= colors.HexColor("#FFFDE7")
DARK_RED    = colors.HexColor("#B71C1C")
LIGHT_RED   = colors.HexColor("#FBE9E7")
LIGHT_GRAY  = colors.HexColor("#F5F5F5")
RED_TEXT    = colors.HexColor("#CC0000")
GRID_COLOR  = colors.HexColor("#BFBFBF")
WHITE       = colors.white
BLACK       = colors.black

# Ancho disponible en A4 con márgenes de 1.5cm: ~510pt
# Columnas del detalle: Nombre | Día | Fecha | Entró | Salió | Comentarios | Hs
DETAIL_COLS = [90, 28, 108, 54, 54, 106, 70]  # total = 510


def _detail_table(data: dict) -> Table:
    header = ["Nombre", "Día", "Fecha", "Entró", "Salió", "Comentarios", "HHH:mm:ss"]
    rows = [header]
    falto_rows = []

    first_name = True
    for i, reg in enumerate(data["registros"]):
        comentario = reg.get("comentarios") or ""
        if "falt" in comentario.lower():
            falto_rows.append(i + 1)  # +1 por el header
        rows.append([
            data["nombre"] if first_name else "",
            reg.get("dia", ""),
            reg.get("fecha", ""),
            reg.get("entro", "") or "",
            reg.get("salio", "") or "",
            comentario,
            reg.get("horas_trabajadas", "") or "",
        ])
        first_name = False

    total_row_idx = len(rows)
    rows.append(["", "", "", "", "", "Total", data["total_horas"]])

    n_data = len(data["registros"])
    row_heights = [18] + [15] * n_data + [17]

    style = [
        # Header
        ("BACKGROUND",  (0, 0), (-1, 0), DARK_BLUE),
        ("TEXTCOLOR",   (0, 0), (-1, 0), WHITE),
        ("FONTNAME",    (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE",    (0, 0), (-1, 0), 9),
        # Data rows
        ("FONTNAME",    (0, 1), (-1, -1), "Helvetica"),
        ("FONTSIZE",    (0, 1), (-1, -1), 8.5),
        # Total row
        ("BACKGROUND",  (0, total_row_idx), (-1, total_row_idx), DARK_GREEN),
        ("TEXTCOLOR",   (0, total_row_idx), (-1, total_row_idx), WHITE),
        ("FONTNAME",    (0, total_row_idx), (-1, total_row_idx), "Helvetica-Bold"),
        ("FONTSIZE",    (0, total_row_idx), (-1, total_row_idx), 9),
        ("ALIGN",       (5, total_row_idx), (5, total_row_idx), "RIGHT"),
        # General
        ("ALIGN",       (0, 0), (-1, -1), "CENTER"),
        ("ALIGN",       (0, 1), (0, -1), "LEFT"),
        ("ALIGN",       (5, 0), (5, 0), "CENTER"),
        ("VALIGN",      (0, 0), (-1, -1), "MIDDLE"),
        ("GRID",        (0, 0), (-1, -1), 0.5, GRID_COLOR),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING",(0, 0), (-1, -1), 5),
    ]

    # Filas alternadas
    for i in range(n_data):
        bg = WHITE if i % 2 == 0 else LIGHT_BLUE
        style.append(("BACKGROUND", (0, i + 1), (-1, i + 1), bg))

    # Faltó Marcación en rojo
    for row_idx in falto_rows:
        style.append(("TEXTCOLOR", (5, row_idx), (5, row_idx), RED_TEXT))

    t = Table(rows, colWidths=DETAIL_COLS, rowHeights=row_heights)
    t.setStyle(TableStyle(style))
    return t


def _calc_table(calculo: dict) -> Table:
    precio = calculo["precio_hora"]
    # Columnas: Etiqueta | Horas | × | Precio/hr | = | Total
    col_widths = [120, 58, 16, 128, 16, 172]  # total = 510

    rows = [
        ["HORAS TOTALES",   format_hours(calculo["total_horas"]),    "×", f"$ {precio:,.2f} / hr",           "=", f"$ {calculo['total_horas_comunes']:,.2f}"],
        ["HORAS EXTRAS",    format_hours(calculo["horas_extras"]),   "×", f"$ {precio:,.2f} / hr",           "=", f"$ {calculo['total_horas_extras']:,.2f}"],
        ["HORAS NOCTURNAS", format_hours(calculo["horas_nocturnas"]),"×", f"$ {precio*0.20:,.2f} / hr (20%)","=", f"$ {calculo['total_horas_nocturnas']:,.2f}"],
    ]

    themes = [
        (DARK_GREEN, LIGHT_GREEN),
        (ORANGE,     LIGHT_ORANGE),
        (DARK_RED,   LIGHT_RED),
    ]

    style = [
        ("FONTSIZE",    (0, 0), (-1, -1), 9),
        ("ALIGN",       (0, 0), (-1, -1), "CENTER"),
        ("ALIGN",       (0, 0), (0, -1), "LEFT"),
        ("ALIGN",       (-1, 0), (-1, -1), "RIGHT"),
        ("VALIGN",      (0, 0), (-1, -1), "MIDDLE"),
        ("GRID",        (0, 0), (-1, -1), 0.5, GRID_COLOR),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING",(0, 0), (-1, -1), 6),
    ]

    for i, (dark, light) in enumerate(themes):
        style += [
            ("BACKGROUND", (0, i), (0, i), dark),
            ("TEXTCOLOR",  (0, i), (0, i), WHITE),
            ("FONTNAME",   (0, i), (0, i), "Helvetica-Bold"),
            ("BACKGROUND", (1, i), (-1, i), light),
            ("FONTNAME",   (1, i), (-1, i), "Helvetica"),
            ("TEXTCOLOR",  (-1, i), (-1, i), dark),
            ("FONTNAME",   (-1, i), (-1, i), "Helvetica-Bold"),
        ]

    t = Table(rows, colWidths=col_widths, rowHeights=[22] * 3)
    t.setStyle(TableStyle(style))
    return t


def _blank_table() -> Table:
    # Etiqueta (120pt) + celda en blanco (390pt) = 510pt
    col_widths = [120, 390]
    rows = [
        ["POR ANTIGÜEDAD:", ""],
        ["ADELANTOS:", ""],
        ["EXTRA:", ""],
    ]
    style = [
        ("FONTNAME",    (0, 0), (0, -1), "Helvetica-Bold"),
        ("FONTNAME",    (1, 0), (1, -1), "Helvetica"),
        ("FONTSIZE",    (0, 0), (-1, -1), 9),
        ("ALIGN",       (0, 0), (-1, -1), "LEFT"),
        ("VALIGN",      (0, 0), (-1, -1), "MIDDLE"),
        ("BACKGROUND",  (0, 0), (0, -1), LIGHT_GRAY),
        ("GRID",        (0, 0), (-1, -1), 0.5, GRID_COLOR),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
    ]
    t = Table(rows, colWidths=col_widths, rowHeights=[22] * 3)
    t.setStyle(TableStyle(style))
    return t


def _total_table() -> Table:
    col_widths = [120, 390]
    rows = [["TOTAL:", "$"]]
    style = [
        ("BACKGROUND",  (0, 0), (0, 0), DARK_BLUE),
        ("TEXTCOLOR",   (0, 0), (0, 0), WHITE),
        ("FONTNAME",    (0, 0), (-1, -1), "Helvetica-Bold"),
        ("FONTSIZE",    (0, 0), (-1, -1), 12),
        ("ALIGN",       (0, 0), (-1, -1), "LEFT"),
        ("VALIGN",      (0, 0), (-1, -1), "MIDDLE"),
        ("BACKGROUND",  (1, 0), (1, 0), colors.HexColor("#BDD7EE")),
        ("TEXTCOLOR",   (1, 0), (1, 0), DARK_BLUE),
        ("GRID",        (0, 0), (-1, -1), 0.5, GRID_COLOR),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
    ]
    t = Table(rows, colWidths=col_widths, rowHeights=[26])
    t.setStyle(TableStyle(style))
    return t


def generate_pdf(data: dict, calculo: dict, output_dir: str) -> str:
    safe_name = data["nombre"].replace(" ", "_").replace("/", "-")
    filename = f"Liquidacion_{safe_name}.pdf"
    filepath = os.path.join(output_dir, filename)

    doc = SimpleDocTemplate(
        filepath,
        pagesize=A4,
        rightMargin=1.5 * cm,
        leftMargin=1.5 * cm,
        topMargin=1.5 * cm,
        bottomMargin=1.5 * cm,
    )

    title_style = ParagraphStyle("title", fontName="Helvetica-Bold", fontSize=13, textColor=BLACK)
    sub_style   = ParagraphStyle("sub",   fontName="Helvetica",      fontSize=9,  textColor=colors.HexColor("#595959"))

    elements = [
        Paragraph("EMPRESA, RUT: .", title_style),
        Spacer(1, 4),
        Paragraph(f"Período: {data['periodo']}", sub_style),
        Spacer(1, 14),
        _detail_table(data),
        Spacer(1, 14),
        _calc_table(calculo),
        Spacer(1, 10),
        _blank_table(),
        Spacer(1, 6),
        _total_table(),
    ]

    doc.build(elements)
    return filepath
