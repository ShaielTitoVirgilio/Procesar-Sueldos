"""
Parser determinista del reporte de horarios (Hoja de Tiempos).

Los PDFs que exporta el reloj de fichadas traen capa de texto, así que las
columnas se leen literal con PyMuPDF en vez de adivinarse con un LLM. Eso
elimina de raíz el problema de confundir "Entró" con "Salió": la columna
`Ent / Sal` se lee tal cual está.

El reporte NO es una tabla de días: es un log cronológico de marcaciones.
Una jornada que arranca 18:30 y termina 02:50 aparece partida en dos filas
con fechas distintas. Por eso acá se devuelve la lista plana de marcaciones
y el emparejado en turnos queda para shifts.py.
"""

from __future__ import annotations

import re
from datetime import date, time

import fitz  # PyMuPDF

# Índices de columna en la tabla del reporte.
COL_DEPTO, COL_DIA, COL_FECHA, COL_REGISTRADOR = 0, 1, 2, 3
COL_HORA, COL_ENT_SAL, COL_COMENTARIOS = 4, 5, 6
COL_HORAS, COL_REG, COL_EXT = 7, 8, 9

MESES = {
    "ene": 1, "feb": 2, "mar": 3, "abr": 4, "may": 5, "jun": 6,
    "jul": 7, "ago": 8, "sep": 9, "set": 9, "oct": 10, "nov": 11, "dic": 12,
}

_RE_FECHA = re.compile(r"([a-záéíóúñ]{3})\.?\s*(\d{1,2}),?\s*(\d{4})", re.IGNORECASE)
_RE_HORA = re.compile(r"^(\d{1,3}):(\d{2}):(\d{2})$")
# Las duraciones pueden pasar de 999hs si el reporte trae una fila corrupta.
_RE_DURACION = re.compile(r"^(\d{1,5}):(\d{2}):(\d{2})$")
_RE_PERIODO = re.compile(r"Desde\s+(.+?)\s+Hasta\s+(.+?)(?:\n|$)")


class PDFSinTextoError(Exception):
    """El PDF no tiene capa de texto (probablemente escaneado)."""


class ReporteInvalidoError(Exception):
    """El PDF se leyó bien pero su contenido no se puede liquidar."""


def _celda(valor) -> str:
    """Normaliza una celda de la tabla: None y espacios raros → cadena vacía."""
    if valor is None:
        return ""
    return str(valor).replace("\n", " ").replace("\xa0", " ").strip()


def parse_fecha(texto: str) -> date | None:
    """'jun. 01, 2026' → date(2026, 6, 1)."""
    m = _RE_FECHA.search(_celda(texto))
    if not m:
        return None
    mes = MESES.get(m.group(1).lower()[:3])
    if not mes:
        return None
    try:
        return date(int(m.group(3)), mes, int(m.group(2)))
    except ValueError:
        return None


def parse_hora(texto: str) -> time | None:
    """'18:32:20' → time(18, 32, 20). Devuelve None si no es una hora del día."""
    m = _RE_HORA.match(_celda(texto))
    if not m:
        return None
    h, mi, s = int(m.group(1)), int(m.group(2)), int(m.group(3))
    if h > 23 or mi > 59 or s > 59:
        return None
    return time(h, mi, s)


def parse_duracion(texto: str) -> float | None:
    """'008:20:57' → 8.349 horas decimales. Acepta más de 24hs (formato HHH)."""
    m = _RE_DURACION.match(_celda(texto))
    if not m:
        return None
    h, mi, s = int(m.group(1)), int(m.group(2)), int(m.group(3))
    if mi > 59 or s > 59:
        return None
    return h + mi / 60 + s / 3600


def _es_fila_encabezado(fila: list) -> bool:
    return _celda(fila[COL_DEPTO]) == "Depto." or _celda(fila[COL_FECHA]) == "Fecha"


def _extraer_periodo(doc) -> str:
    """El período vive en el texto de la página, no en la tabla."""
    # Se busca sobre el texto con saltos de línea: el período termina al final
    # de su renglón, si no arrastra el encabezado de la página siguiente.
    m = _RE_PERIODO.search(doc[0].get_text())
    if m:
        return f"Desde {m.group(1).strip()} Hasta {m.group(2).strip()}"
    return ""


def parse_reporte(pdf_path: str) -> dict:
    """
    Lee el PDF y devuelve las marcaciones en orden cronológico.

    {
      "nombre": "FERNANDA",
      "periodo": "Desde jun. 01 / 2026 ... Hasta jun. 30 / 2026 ...",
      "marcaciones": [
        {"fecha": date, "dia": "lu.", "hora": time|None, "tipo": "E"|"S",
         "comentarios": str|None, "horas_reporte": float|None,
         "reg_reporte": float|None, "ext_reporte": float|None},
        ...
      ],
      "total_periodo": float|None,     # horas totales según el propio reporte
      "reg_periodo": float|None,
      "ext_periodo": float|None,
      "origen": "parser",
    }

    Lanza PDFSinTextoError si el PDF no tiene una tabla legible (escaneado), y
    ReporteInvalidoError si el contenido no se puede liquidar tal cual viene.
    """
    doc = fitz.open(pdf_path)
    try:
        nombre = ""
        marcaciones = []
        total_periodo = reg_periodo = ext_periodo = None
        # La fecha y el día solo aparecen en la primera fila de cada grupo;
        # las filas siguientes vienen vacías y heredan el valor anterior.
        fecha_actual: date | None = None
        dia_actual = ""
        hubo_tabla = False
        totales_periodo = 0
        sin_fecha = 0

        for pagina in doc:
            tablas = pagina.find_tables()
            if not tablas.tables:
                continue
            hubo_tabla = True

            # Se recorren TODAS las tablas de la página: si alguna vez el
            # reporte queda fragmentado en dos, quedarse con la primera
            # perdería marcaciones en silencio.
            for tabla in tablas.tables:
                for fila in tabla.extract():
                    if len(fila) < 10 or _es_fila_encabezado(fila):
                        continue

                    ent_sal = _celda(fila[COL_ENT_SAL])
                    registrador = _celda(fila[COL_REGISTRADOR])

                    # Fecha/día: solo actualizar cuando la fila los trae.
                    nueva_fecha = parse_fecha(fila[COL_FECHA])
                    if nueva_fecha:
                        fecha_actual = nueva_fecha
                    if _celda(fila[COL_DIA]):
                        dia_actual = _celda(fila[COL_DIA])

                    # Fila de totales (del día, del período, del departamento).
                    if ent_sal.startswith("Total"):
                        if ent_sal in ("Total Período", "Total Periodo"):
                            totales_periodo += 1
                            if totales_periodo > 1:
                                raise ReporteInvalidoError(
                                    "El PDF contiene el reporte de más de un "
                                    "empleado. Exportá y procesá un reporte por "
                                    "persona."
                                )
                            total_periodo = parse_duracion(fila[COL_HORAS])
                            reg_periodo = parse_duracion(fila[COL_REG])
                            ext_periodo = parse_duracion(fila[COL_EXT])
                        continue

                    # Fila con el nombre del empleado: trae registrador y no es
                    # una marcación ni una firma.
                    if (
                        registrador
                        and not registrador.startswith("Firma")
                        and ent_sal not in ("Entró", "Salió")
                    ):
                        if not nombre:
                            nombre = registrador
                        elif registrador != nombre:
                            raise ReporteInvalidoError(
                                f"El PDF contiene el reporte de más de un empleado "
                                f"({nombre} y {registrador}). Exportá y procesá un "
                                f"reporte por persona."
                            )

                    if ent_sal not in ("Entró", "Salió"):
                        continue

                    if fecha_actual is None:
                        # Marcación antes de cualquier fecha: se cuenta para
                        # abortar después en vez de liquidar datos incompletos.
                        sin_fecha += 1
                        continue

                    marcaciones.append(
                        {
                            "fecha": fecha_actual,
                            "dia": dia_actual,
                            "hora": parse_hora(fila[COL_HORA]),
                            "tipo": "E" if ent_sal == "Entró" else "S",
                            "comentarios": _celda(fila[COL_COMENTARIOS]) or None,
                            "horas_reporte": parse_duracion(fila[COL_HORAS]),
                            "reg_reporte": parse_duracion(fila[COL_REG]),
                            "ext_reporte": parse_duracion(fila[COL_EXT]),
                        }
                    )

        if not hubo_tabla or not marcaciones:
            raise PDFSinTextoError(
                "No se encontró una tabla de marcaciones legible en el PDF."
            )

        if sin_fecha:
            # Si se perdieron marcaciones por no tener fecha, el reporte quedó
            # incompleto y liquidarlo daría de menos sin avisar.
            raise ReporteInvalidoError(
                f"{sin_fecha} marcaciones del PDF no tienen fecha asociada. "
                "El reporte está incompleto o tiene un formato inesperado."
            )

        return {
            "nombre": (nombre or "SIN NOMBRE").upper(),
            "periodo": _extraer_periodo(doc),
            "marcaciones": marcaciones,
            "total_periodo": total_periodo,
            "reg_periodo": reg_periodo,
            "ext_periodo": ext_periodo,
            "origen": "parser",
        }
    finally:
        doc.close()
