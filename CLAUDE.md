# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Qué hace este proyecto

Sistema de liquidación de sueldos. Recibe el PDF de "Hoja de Tiempos" que exporta
el reloj de fichadas de la empresa, lo parsea, empareja las marcaciones en turnos,
calcula horas extras y nocturnas, y genera un Excel descargable con la liquidación.

Se usa localmente: el usuario corre `python3 app.py` y accede a `http://localhost:5000`.

## Cómo correr

```bash
# Instalar dependencias (solo la primera vez)
pip3 install -r requirements.txt

# Levantar la app web
python3 app.py
# → http://localhost:5000

# Versión CLI (alternativa sin web)
python3 main.py

# Probar el pipeline contra reportes reales y ver la conciliación
python3 probar_reportes.py <carpeta_salida> <reporte.pdf> [...]
```

El entorno del usuario corre **Python 3.9.6**. No usar sintaxis de 3.10+
(`int | None` evaluado en runtime, `match`, etc.) sin `from __future__ import annotations`.

## El formato del reporte de entrada

Esto es lo más importante de entender, porque casi todos los bugs históricos
salieron de malinterpretarlo.

El PDF **no es una tabla de días**: es un **log cronológico de marcaciones**.
Columnas: `Depto. | Día | Fecha | Registrador | Hora | Ent / Sal | Comentarios | HHH:mm:ss | REG | EXT`.

- Los empleados entran ~18:00 y salen de madrugada, así que **una jornada continua
  cruza la medianoche** y aparece partida en dos filas con fechas distintas.
- La fila con fecha `jun. 02` contiene tanto el `Salió` que **cierra** el turno del
  día 01 como el `Entró` que **abre** el turno del día 02. Leerlo como
  "entro/salio del día 2" es el error clásico.
- La columna `Fecha` solo aparece en la primera fila de cada grupo; las siguientes
  vienen vacías y **heredan** la fecha de arriba.
- La duración (`HHH:mm:ss`) aparece en la fila del `Salió` que cierra el turno.
- `REG`/`EXT` del reporte se calculan **por día**, no por turno continuo.
- Hay turnos partidos (mediodía + noche) y marcaciones faltantes
  (`Faltó Marcación`), a veces varias el mismo día.
- El reporte puede traer basura propia: en un caso real una fila daba `750:59:53`
  porque la entrada había quedado fuera del período.

## Arquitectura

Flujo: PDF → marcaciones planas → turnos → cálculos → Excel.

```
pdf_parser.py   Parser DETERMINISTA con PyMuPDF find_tables(). Los PDFs traen
                capa de texto, así que las columnas se leen literal. Lee la
                columna "Ent / Sal" tal cual: no puede confundir entrada con
                salida. Devuelve la lista plana de marcaciones + total del
                período. No hay IA en ninguna parte del pipeline.
                Lanza PDFSinTextoError si el PDF no tiene capa de texto
                (escaneado) y ReporteInvalidoError si el contenido no se puede
                liquidar (más de un empleado, marcaciones sin fecha).

shifts.py       Empareja las marcaciones en turnos y detecta anomalías. Como el
                reporte trae la fecha de cada marcación, no hay que inferir nada
                para cruzar la medianoche. También calcula el solape nocturno.

calculator.py   Totales sobre turnos válidos + conciliación contra las columnas
                del reporte original.

excel_generator.py  Excel con una fila por turno (entrada y salida como fecha+hora
                    completas), tabla aparte de anomalías con columna a completar
                    a mano, sección de cálculo con fórmulas vivas, ajustes y
                    conciliación.

templates/index.html  UI vanilla JS. Drag & drop del PDF, input de precio,
                      fetch POST a /procesar, descarga automática del blob.

app.py          Flask. POST /procesar recibe PDF + precio_hora, orquesta el
                pipeline y devuelve el .xlsx.
```

## Reglas de negocio clave

- **Turno** = jornada continua (un `Entró` y el `Salió` que lo cierra). Se imputa
  al día en que **arrancó**, no al día en que cerró.
- **Horas extras**: `max(0, horas_turno - 8)` **por jornada continua**, no por día.
  Un día con dos turnos de 5hs y 3hs **no** genera extras. El reporte original sí
  las cuenta por día, así que los totales pueden diferir a propósito; la sección
  de conciliación del Excel lo deja explícito.
- **Horas nocturnas**: las trabajadas entre **00:00 y 06:30**, calculadas como
  solape real del intervalo del turno con esa ventana. Se pagan al **20%** del
  valor hora, además de las horas comunes.
- **Anomalías**: todo turno con marcación incompleta (faltó marcar, huérfano,
  salida anterior a la entrada, más de 16hs, o discrepancia con la duración del
  reporte) queda **fuera de todos los totales** y se liquida a mano. La
  granularidad es el **turno**, no el día: si un día tiene un turno bueno y uno
  roto, el bueno se liquida igual.
- El Excel deja para completar a mano: Antigüedad, Extra, Adelantos y las horas
  de las jornadas anómalas.

## Estructura de datos interna

`extract_data_from_pdf()` devuelve:

```python
{
  "nombre": "FERNANDA",
  "periodo": "Desde jun. 01 / 2026 0:0:0 Hasta jun. 30 / 2026 23:59:59",
  "marcaciones": [
    {"fecha": date(2026, 6, 1), "dia": "lu.", "hora": time(18, 32, 20), "tipo": "E",
     "comentarios": None, "horas_reporte": None,
     "reg_reporte": None, "ext_reporte": None},
  ],
  "total_periodo": 199.553,   # horas decimales, del propio reporte
  "reg_periodo": 184.477,
  "ext_periodo": 15.076,
  "origen": "parser",          # o "vision"
}
```

`construir_turnos(marcaciones)` devuelve turnos:

```python
{"fecha_jornada": date, "dia_jornada": "lu.", "inicio": datetime|None,
 "fin": datetime|None, "horas": float, "horas_reporte": float|None,
 "extras": float, "nocturnas": float, "valido": bool,
 "motivo": str|None, "comentarios": str|None}
```

## Validación contra reportes reales

El pipeline concilia exacto contra los totales del propio reporte:

| Empleado | Turnos válidos | Anomalías | Horas liquidadas | Total del reporte |
|---|---|---|---|---|
| FERNANDA | 24 | 0 | 199:33:12 | 199:33:12 ✓ |
| GABI TECHERA | 10 | 9 | 076:07:33 | 076:07:33 ✓ |
| JOAQUIN | 25 | 11 | 141:17:40 | 908:43:13 (incluye 750:59:53 de basura) |

Las extras también coinciden al segundo con la columna `EXT` del reporte en los
casos sin turnos partidos (Fernanda, Gabi).

## Sin IA y sin red

El proyecto **no usa ningún LLM** y no hace llamadas de red. Se sacó Groq por
completo (commit de agosto 2026): el reporte se parsea de forma determinista, así
que el mismo PDF siempre da el mismo resultado. No hay variables de entorno ni
`.env` que configurar.

Si algún día llega un PDF escaneado, el parser tira `PDFSinTextoError` con un
mensaje claro en vez de intentar adivinar.

## Compilar el .exe de Windows

No se puede generar el `.exe` desde macOS/Linux (PyInstaller no compila cruzado).
El build corre en un runner de Windows vía GitHub Actions:

- `procesar_sueldos.spec` — spec de PyInstaller (modo onefile). Empaqueta
  `templates/` dentro del exe.
- `.github/workflows/build-windows-exe.yml` — corre en cada push a `main` (o
  manual con "Run workflow"), instala `requirements.txt` + `pyinstaller`, compila
  con el spec, y sube `dist/LiquidacionDeSueldos.exe` como artifact.
- `app.py` detecta si corre "frozen" (`sys.frozen`) para resolver `templates/`
  desde `sys._MEIPASS`. El `.exe` no necesita ningún archivo al lado.
