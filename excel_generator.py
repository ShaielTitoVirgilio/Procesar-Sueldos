import os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from calculator import format_hours


# ── Helpers de estilo ───────────────────────────────────────────────────────

def _thin_border(color="BFBFBF"):
    s = Side(style="thin", color=color)
    return Border(left=s, right=s, top=s, bottom=s)


def _fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)


def _font(bold=False, size=10, color="000000"):
    return Font(bold=bold, size=size, color=color)


def _align(h="center", v="center"):
    return Alignment(horizontal=h, vertical=v)


def _fill_range(ws, r1, c1, r2, c2, fill_obj, border_obj=None):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=c)
            cell.fill = fill_obj
            if border_obj:
                cell.border = border_obj


# ── Generador principal ─────────────────────────────────────────────────────

def generate_excel(data: dict, calculo: dict, output_dir: str) -> str:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = data["nombre"][:31]

    # Anchos de columna: Nombre | Día | Fecha | Entró | Salió | Comentarios | Hs
    col_widths = [18, 5, 20, 11, 11, 20, 14]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    brd = _thin_border()
    row = 1

    # ── Cabecera del documento ──────────────────────────────────────────────
    ws.merge_cells(f"A{row}:G{row}")
    ws[f"A{row}"] = "EMPRESA, RUT: ."
    ws[f"A{row}"].font = _font(bold=True, size=12)
    ws[f"A{row}"].alignment = _align("left")
    row += 1

    ws.merge_cells(f"A{row}:G{row}")
    ws[f"A{row}"] = f"Período: {data['periodo']}"
    ws[f"A{row}"].font = _font(size=9, color="595959")
    ws[f"A{row}"].alignment = _align("left")
    row += 2

    # ── Encabezado de tabla ─────────────────────────────────────────────────
    headers = ["Nombre", "Día", "Fecha", "Entró", "Salió", "Comentarios", "HHH:mm:ss"]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=row, column=c, value=h)
        cell.font = _font(bold=True, color="FFFFFF", size=10)
        cell.fill = _fill("1F4E79")
        cell.alignment = _align()
        cell.border = brd
    ws.row_dimensions[row].height = 20
    row += 1

    # ── Filas de datos ──────────────────────────────────────────────────────
    first_name = True
    for i, reg in enumerate(data["registros"]):
        bg = "FFFFFF" if i % 2 == 0 else "EDF2F8"
        comentario = reg.get("comentarios") or ""
        is_falto = "falt" in comentario.lower()

        values = [
            data["nombre"] if first_name else "",
            reg.get("dia", ""),
            reg.get("fecha", ""),
            reg.get("entro", "") or "",
            reg.get("salio", "") or "",
            comentario,
            reg.get("horas_trabajadas", "") or "",
        ]
        first_name = False

        for c, val in enumerate(values, 1):
            cell = ws.cell(row=row, column=c, value=val)
            cell.fill = _fill(bg)
            cell.alignment = _align()
            cell.border = brd
            if is_falto and c == 6:
                cell.font = _font(color="CC0000")
        row += 1

    # ── Fila Total horas ────────────────────────────────────────────────────
    _fill_range(ws, row, 1, row, 7, _fill("2E7D32"), brd)
    ws.cell(row=row, column=6).value = "Total"
    ws.cell(row=row, column=6).font = _font(bold=True, color="FFFFFF")
    ws.cell(row=row, column=6).alignment = _align("right")
    ws.cell(row=row, column=7).value = data["total_horas"]
    ws.cell(row=row, column=7).font = _font(bold=True, color="FFFFFF")
    ws.cell(row=row, column=7).alignment = _align()
    ws.row_dimensions[row].height = 18
    row += 2

    # ── Sección de cálculos ─────────────────────────────────────────────────
    precio = calculo["precio_hora"]

    calc_items = [
        (
            "HORAS TOTALES",
            calculo["total_horas"],
            f"$ {precio:,.2f} / hr",
            calculo["total_horas_comunes"],
            "E8F5E9", "2E7D32",
        ),
        (
            "HORAS EXTRAS",
            calculo["horas_extras"],
            f"$ {precio:,.2f} / hr",
            calculo["total_horas_extras"],
            "FFFDE7", "E65100",
        ),
        (
            "HORAS NOCTURNAS",
            calculo["horas_nocturnas"],
            f"$ {precio * 0.20:,.2f} / hr (20%)",
            calculo["total_horas_nocturnas"],
            "FBE9E7", "B71C1C",
        ),
    ]

    for label, horas, precio_str, total, bg_light, bg_dark in calc_items:
        ws.row_dimensions[row].height = 22

        # A-B: etiqueta (fondo oscuro)
        ws.merge_cells(f"A{row}:B{row}")
        ws[f"A{row}"] = label
        ws[f"A{row}"].font = _font(bold=True, color="FFFFFF", size=10)
        ws[f"A{row}"].fill = _fill(bg_dark)
        ws[f"A{row}"].alignment = _align("left")
        ws[f"A{row}"].border = brd
        ws.cell(row=row, column=2).fill = _fill(bg_dark)
        ws.cell(row=row, column=2).border = brd

        # C: horas
        ws.cell(row=row, column=3).value = format_hours(horas)
        ws.cell(row=row, column=3).font = _font(bold=True, size=10)
        ws.cell(row=row, column=3).fill = _fill(bg_light)
        ws.cell(row=row, column=3).alignment = _align()
        ws.cell(row=row, column=3).border = brd

        # D: ×
        ws.cell(row=row, column=4).value = "×"
        ws.cell(row=row, column=4).fill = _fill(bg_light)
        ws.cell(row=row, column=4).alignment = _align()
        ws.cell(row=row, column=4).border = brd

        # E: precio/hr
        ws.cell(row=row, column=5).value = precio_str
        ws.cell(row=row, column=5).fill = _fill(bg_light)
        ws.cell(row=row, column=5).alignment = _align()
        ws.cell(row=row, column=5).border = brd

        # F: =
        ws.cell(row=row, column=6).value = "="
        ws.cell(row=row, column=6).fill = _fill(bg_light)
        ws.cell(row=row, column=6).alignment = _align()
        ws.cell(row=row, column=6).border = brd

        # G: total $
        ws.cell(row=row, column=7).value = f"$ {total:,.2f}"
        ws.cell(row=row, column=7).font = _font(bold=True, color=bg_dark, size=10)
        ws.cell(row=row, column=7).fill = _fill(bg_light)
        ws.cell(row=row, column=7).alignment = _align("right")
        ws.cell(row=row, column=7).border = brd

        row += 1

    row += 1

    # ── Filas en blanco (se completan a mano) ───────────────────────────────
    blank_items = [
        ("POR ANTIGÜEDAD:", "D6EAF8"),
        ("ADELANTOS:", "FADBD8"),
        ("EXTRA:", "D5F5E3"),
    ]

    for label, bg in blank_items:
        ws.row_dimensions[row].height = 22

        ws.cell(row=row, column=1).value = label
        ws.cell(row=row, column=1).font = _font(bold=True, size=10)
        ws.cell(row=row, column=1).fill = _fill("F5F5F5")
        ws.cell(row=row, column=1).alignment = _align("left")
        ws.cell(row=row, column=1).border = brd

        for c in range(2, 8):
            cell = ws.cell(row=row, column=c)
            cell.fill = _fill(bg)
            cell.border = brd

        row += 1

    row += 1

    # ── Fila TOTAL ──────────────────────────────────────────────────────────
    ws.row_dimensions[row].height = 26

    ws.merge_cells(f"A{row}:B{row}")
    ws[f"A{row}"] = "TOTAL:"
    ws[f"A{row}"].font = _font(bold=True, size=13, color="FFFFFF")
    ws[f"A{row}"].fill = _fill("1F4E79")
    ws[f"A{row}"].alignment = _align("left")
    ws[f"A{row}"].border = brd
    ws.cell(row=row, column=2).fill = _fill("1F4E79")
    ws.cell(row=row, column=2).border = brd

    ws.cell(row=row, column=3).value = "$"
    ws.cell(row=row, column=3).font = _font(bold=True, size=13, color="1F4E79")
    ws.cell(row=row, column=3).fill = _fill("BDD7EE")
    ws.cell(row=row, column=3).alignment = _align("left")
    ws.cell(row=row, column=3).border = brd

    for c in range(4, 8):
        ws.cell(row=row, column=c).fill = _fill("BDD7EE")
        ws.cell(row=row, column=c).border = brd

    # Guardar
    safe_name = data["nombre"].replace(" ", "_").replace("/", "-")
    filename = f"Liquidacion_{safe_name}.xlsx"
    filepath = os.path.join(output_dir, filename)
    wb.save(filepath)
    return filepath
