"""RDA Pólizas D&A — shared helpers (month keys, output folders, Excel COM).
'M06-26' (M + month + '-' + year) is the single source of truth for the 'Mes' column.
win32com is imported inside abrir_excel(), so this file imports cleanly without Excel.
"""

import calendar
import math
import os
import re
import unicodedata
from datetime import datetime

# Month key as written in the 'Mes' column of the 'Base' sheet: 'M06-26'.
FORMATO_CLAVE_MES = "M%m-%y"

MESES_ES = {
    1: "enero", 2: "febrero", 3: "marzo", 4: "abril", 5: "mayo", 6: "junio",
    7: "julio", 8: "agosto", 9: "septiembre", 10: "octubre", 11: "noviembre",
    12: "diciembre",
}


# --- Month keys ---
def clave_mes(fecha):
    """datetime(2026, 6, 15) -> 'M06-26'."""
    return fecha.strftime(FORMATO_CLAVE_MES)


def parse_clave_mes(clave):
    """'M06-26' -> datetime(2026, 6, 1). Raises ValueError on a malformed key
    so a typo fails loudly instead of producing an empty matrix."""
    texto = str(clave).strip().upper()
    try:
        return datetime.strptime(texto, "M%m-%y")
    except ValueError:
        raise ValueError(
            f"La clave de mes '{clave}' no tiene el formato esperado 'M06-26' "
            f"(M + mes de 2 dígitos + '-' + año de 2 dígitos)."
        )


def mes_anterior(fecha):
    """First day of the PREVIOUS month (day 1 first, so March 31 never becomes Feb 31)."""
    primero = fecha.replace(day=1)
    if primero.month == 1:
        return primero.replace(year=primero.year - 1, month=12)
    return primero.replace(month=primero.month - 1)


def mes_de_cierre(fecha=None):
    """First day of the closing month: None = today's month, a month key ('M10-26') or a datetime."""
    if fecha is None:
        fecha = datetime.today()
    elif isinstance(fecha, str):
        fecha = parse_clave_mes(fecha)
    return fecha.replace(day=1)


def ultimo_dia_mes(fecha):
    """Last day of the month of `fecha` (any day of October 2026 -> 31.10.2026)."""
    return fecha.replace(day=calendar.monthrange(fecha.year, fecha.month)[1])


def claves_mes_actual_y_anterior(fecha=None):
    """Pair (clave_anterior, clave_actual) for 'Variaciones'. `fecha` is a datetime,
    a month key ('M07-26') to re-run a past month, or None for the current month."""
    if fecha is None:
        fecha = datetime.today()
    elif isinstance(fecha, str):
        fecha = parse_clave_mes(fecha)

    return clave_mes(mes_anterior(fecha)), clave_mes(fecha)


def etiqueta_mes_es(clave):
    """'M06-26' -> 'junio 2026' (for status messages)."""
    fecha = parse_clave_mes(clave)
    return f"{MESES_ES[fecha.month]} {fecha.year}"


# --- Output folder ---
def carpeta_output_desde_input(ruta_input):
    """'Output' folder beside an 'Input' folder, or inside any other chosen folder.
    A folder already named 'Output' is returned as is, so steps never nest Output/Output."""
    ruta = os.path.normpath(ruta_input)
    nombre = os.path.basename(ruta).lower()
    if nombre == "output":
        return ruta
    if nombre == "input":
        return os.path.join(os.path.dirname(ruta), "Output")
    return os.path.join(ruta, "Output")


# --- Excel COM plumbing (shared by Poliza_SAP and Comparativos) ---
def norm_texto(texto):
    """Trim, upper-case and drop accents, tolerating None. 'Cebe' -> 'CEBE'."""
    if texto is None:
        return ""
    limpio = unicodedata.normalize("NFKD", str(texto))
    limpio = limpio.encode("ascii", "ignore").decode("ascii")
    return " ".join(limpio.upper().split())


# Excel error values as pywin32 returns them from Range.Value2 (CVErr ints).
CODIGOS_ERROR_EXCEL = {
    -2146826288: "#NULL!",
    -2146826281: "#DIV/0!",
    -2146826273: "#VALUE!",
    -2146826265: "#REF!",
    -2146826259: "#NAME?",
    -2146826252: "#NUM!",
    -2146826246: "#N/A",
    -2146826245: "#GETTING_DATA",
}


def error_de_excel(valor):
    """Excel error text ('#N/A', '#REF!'...) of a cell value, or None. Accepts CVErr ints and literal text."""
    if isinstance(valor, bool):          # bool is an int subclass: exclude it first
        return None
    if isinstance(valor, int):
        return CODIGOS_ERROR_EXCEL.get(valor)
    if isinstance(valor, str) and valor.strip() in CODIGOS_ERROR_EXCEL.values():
        return valor.strip()
    return None


# Zero-width/direction marks, BOM and soft hyphen: invisible and NOT removed by str.strip().
INVISIBLES = re.compile("[\u00ad\u200b-\u200f\u2060\ufeff]")


def es_vacio_excel(valor):
    """True for a cell that holds nothing visible: None, or text made only of whitespace/invisible characters."""
    return valor is None or (isinstance(valor, str) and not INVISIBLES.sub("", valor).strip())


# Dash-like characters an accounting format may leave in a cell that holds no amount.
GUIONES_EXCEL = frozenset("-\u2010\u2011\u2012\u2013\u2014\u2015\u2212")


def motivo_reserva_omitida(valor):
    """Why a RESERVA ($) cell carries no amount ('blanco', 'guion' or 'cero'), or None when it has one.
    Such rows are left out of the policy; an Excel error or any other text is NOT omittable (it must be fixed)."""
    if isinstance(valor, bool):
        return None
    if es_vacio_excel(valor):
        return "blanco"
    if isinstance(valor, str):
        texto = INVISIBLES.sub("", valor).strip().removeprefix("$").strip()   # '$ -' is a dash too
        return "guion" if texto and all(c in GUIONES_EXCEL for c in texto) else None
    if isinstance(valor, (int, float)) and valor == 0:
        return "cero"
    return None


# Digits with optional, well-formed thousands commas: '1,23' and '1.234,50' are refused, never guessed.
_NUMERO = r"(?:[1-9][0-9]{0,2}(?:,[0-9]{3})+(?:\.[0-9]*)?|[0-9]+(?:\.[0-9]*)?|\.[0-9]+)"
_IMPORTE = re.compile(rf"([+-])?\s*(\$)?\s*([+-])?\s*({_NUMERO})\s*([+-])?")
_PARENTESIS = re.compile(r"(\$)?\s*\((.*)\)")


def importe_de_texto(texto):
    """Amount typed as TEXT ('$1,234.50', '(500)' = -500, '500-') -> float, or None when it is not clearly one."""
    limpio = INVISIBLES.sub("", texto).strip()
    parentesis = _PARENTESIS.fullmatch(limpio)
    if parentesis:
        limpio = parentesis.group(2).strip()
    partes = _IMPORTE.fullmatch(limpio)
    if not partes:
        return None
    antes, moneda, medio, numero, despues = partes.groups()
    signos = [s for s in (antes, medio, despues) if s]
    # At most one sign or one pair of parentheses, and one '$'.
    if len(signos) + bool(parentesis) > 1 or (moneda and parentesis and parentesis.group(1)):
        return None
    valor = float(numero.replace(",", ""))
    if not math.isfinite(valor):
        return None
    return -valor if parentesis or signos == ["-"] else valor


def abrir_excel():
    """Start a PRIVATE Excel instance and return (app, pythoncom).
    DispatchEx, not Dispatch: Dispatch would attach to the user's open Excel and
    our app.Quit() would close THEIR workbooks."""
    try:
        import pythoncom
        import win32com.client as win32
    except ImportError:
        raise RuntimeError(
            "Este proceso necesita 'pywin32' y Excel instalado.\n\n"
            "Instálalo con:   pip install pywin32"
        )

    pythoncom.CoInitialize()

    app = win32.DispatchEx("Excel.Application")
    app.Visible          = False
    app.DisplayAlerts    = False
    app.ScreenUpdating   = False
    app.AskToUpdateLinks = False
    app.EnableEvents     = False

    return app, pythoncom


def cerrar_excel(app, wb, pythoncom):
    """Close everything in order and never raise (called from `finally`).
    A leaked EXCEL.EXE keeps the file locked and the next run fails confusingly."""
    try:
        if wb is not None:
            wb.Close(SaveChanges=False)
    except Exception:
        pass
    try:
        if app is not None:
            app.CutCopyMode = False
            app.ScreenUpdating = True
            app.EnableEvents = True
            app.Quit()
    except Exception:
        pass
    try:
        if pythoncom is not None:
            pythoncom.CoUninitialize()
    except Exception:
        pass


def hoja_por_nombre(wb, nombre):
    """Sheet by name: exact match first, loose (case/accent-insensitive) as fallback.
    The exact pass matters: two sheets may differ only by case or accents."""
    for ws in wb.Worksheets:
        if str(ws.Name) == nombre:
            return ws

    objetivo = norm_texto(nombre)
    for ws in wb.Worksheets:
        if norm_texto(ws.Name) == objetivo:
            return ws

    disponibles = [str(ws.Name) for ws in wb.Worksheets]
    raise ValueError(
        f"El libro no tiene una pestaña llamada '{nombre}'.\n\n"
        f"Pestañas encontradas: {disponibles}"
    )


# --- Quick check: python utils.py ---
if __name__ == "__main__":
    print("Hoy            :", claves_mes_actual_y_anterior())
    print("Corriendo jul26:", claves_mes_actual_y_anterior("M07-26"))
    print("Cruce de año   :", claves_mes_actual_y_anterior("M01-26"))
    print("Etiqueta       :", etiqueta_mes_es("M06-26"))
    print("Output (Input) :", carpeta_output_desde_input(r"C:\RDA\Input"))
    print("Output (otra)  :", carpeta_output_desde_input(r"C:\RDA\Reservas"))
