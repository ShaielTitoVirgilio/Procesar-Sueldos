def parse_time_to_hours(time_str: str) -> float:
    """Convierte HHH:MM:SS a horas decimales."""
    if not time_str:
        return 0.0
    parts = time_str.split(":")
    h = int(parts[0])
    m = int(parts[1]) if len(parts) > 1 else 0
    s = int(parts[2]) if len(parts) > 2 else 0
    return h + m / 60 + s / 3600


def format_hours(decimal_hours: float) -> str:
    """Convierte horas decimales a formato HH:MM."""
    total_seconds = round(decimal_hours * 3600)
    h = total_seconds // 3600
    m = (total_seconds % 3600) // 60
    return f"{h:02d}:{m:02d}"


def calculate_overtime_hours(registros: list) -> float:
    """Suma de horas trabajadas que superan las 8hs por día (solo el exceso)."""
    total = 0.0
    for reg in registros:
        hw = reg.get("horas_trabajadas")
        if hw:
            worked = parse_time_to_hours(hw)
            if worked > 8:
                total += worked - 8
    return total


def calculate_night_hours(registros: list) -> float:
    """
    Horas nocturnas = horas desde la medianoche (00:00) hasta la hora de salida,
    cuando la salida es en la madrugada (hora de salida < 12).
    Ej: sale a las 02:48 → 2hs 48min nocturnas.
    """
    total = 0.0
    for reg in registros:
        salio = reg.get("salio")
        hw = reg.get("horas_trabajadas")
        if salio and hw:
            parts = salio.split(":")
            exit_h = int(parts[0])
            exit_m = int(parts[1])
            exit_s = int(parts[2]) if len(parts) > 2 else 0
            if exit_h < 12:
                total += exit_h + exit_m / 60 + exit_s / 3600
    return total


def calculate_salary(data: dict, precio_hora: float) -> dict:
    total_horas = parse_time_to_hours(data["total_horas"])
    horas_extras = calculate_overtime_hours(data["registros"])
    horas_nocturnas = calculate_night_hours(data["registros"])

    return {
        "total_horas": total_horas,
        "horas_extras": horas_extras,
        "horas_nocturnas": horas_nocturnas,
        "precio_hora": precio_hora,
        "total_horas_comunes": total_horas * precio_hora,
        "total_horas_extras": horas_extras * precio_hora,
        "total_horas_nocturnas": horas_nocturnas * (precio_hora * 0.20),
    }
