"""RDA Pólizas D&A — builds the 'Variaciones' sheet: five blocks, one per sales CHANNEL (the 'CT' column of 'Base').
Optionally pastes the channel templates into 'Base' first (paste_reserve_templates.py), in memory so the matrices see them.
Amounts in B and D are VALUES summed in pandas; everything else is a LIVE FORMULA, as in the hand-made sheet.
Then hands the file to build_comparison_pivots.py for the PivotTables (needs Excel; if it fails, the saved sheet is kept)."""

import math
import os
import re
import shutil
import unicodedata
from difflib import SequenceMatcher

import pandas as pd
from openpyxl import load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from utils import carpeta_output_desde_input, claves_mes_actual_y_anterior, etiqueta_mes_es, parse_clave_mes

# --- Sheets and source columns ---
HOJA_BASE        = "Base"
HOJA_VARIACIONES = "Variaciones"

# Matched by NORMALISED name (trimmed, case-folded): the real file has 'Importe ' with a trailing space.
COL_MES       = "Mes"
COL_AGRUPADOR = "Agrupador"
COL_IMPORTE   = "Importe"
# Channel of each row = 'CT' (ECOMM/HD/...), NOT 'Canal Venta' (the raw CANAL cell).
COL_CANAL     = "CT"
# Read only to spot rows of an OLDER paste (channel in 'Canal Venta', 'CT' blank).
COL_CANAL_VENTA = "Canal Venta"

# Header row of 'Base' is found by its content (padding rows above it have changed); this is only the fallback.
FILA_ENCABEZADO_BASE_DEFAULT = 7


# --- The five blocks ---
# One block per CHANNEL ('CT' of 'Base'), also the title of each 'RESERVAS MANUALES <CANAL>' template: the ONE place to configure channels.
# titulo = block title in 'Variaciones'; canal = value written to 'CT' on paste; canales = every accepted spelling (see resolver_grupo).
GRUPOS = [
    {"titulo": "Smkt Regionales", "canal": "REGIONALES", "canales": ["REGIONALES"]},
    {"titulo": "Proximity",       "canal": "PROXIMITY",  "canales": ["PROXIMITY"]},
    {"titulo": "Smkt Nacionales", "canal": "NACIONALES", "canales": ["NACIONALES"]},
    {"titulo": "ECOMMERCE",       "canal": "ECOMM",      "canales": ["ECOMM", "ECOMMERCE", "E-COMMERCE"]},
    {"titulo": "HD",              "canal": "HD",         "canales": ["HD"]},
]


# --- Concept catalogue (row labels of every matrix) ---
# The stakeholder's fixed list (row order follows it). It does not match 'Agrupador' word for word: emparejar_concepto() links them.
CONCEPTOS_VARIACIONES = [
    "RENTA DE ESPACIOS",
    "DESCUENTO LOGÍSTICO",
    "STALES",
    "PLAN DE CRECIMIENTO",
    "DESCUENTO POR NO DEVOLUCIÓN",
    "DESCUENTO PROMOCIONAL",
    "APERTURA / APOYOS",
    "DESCUENTO FIJO",
    "DESCUENTO ESPECIAL",
    "PUBLICIDAD",
    "DIFERENCIA EN PRECIO",
]

# Filler words ignored when matching: 'RENTA DE ESPACIOS' must equal 'RENTAS DE ESPACIO'.
PALABRAS_VACIAS = {"DE", "DEL", "LA", "LAS", "EL", "LOS", "Y", "POR", "EN",
                   "A", "AL", "CON", "PARA"}

# Similarity needed in the THIRD pass only (typos): the only true match reaching it scores 0.95, the best false one 0.72, so 0.86 sits in the gap.
UMBRAL_SIMILITUD = 0.86

# An 'Agrupador' matching no concept gets its own bottom row and is reported, so no money drops out of a Grand Total.
AGREGAR_NO_MAPEADOS = True

# False (stakeholder's call): print only concepts with activity; True: print all 11 so the five blocks line up.
MOSTRAR_CONCEPTOS_SIN_MOVIMIENTO = False


# --- Layout of one block (1-based column indexes) ---
COL_CONCEPTO = 1   # A
COL_MES_ANT  = 2   # B
COL_SEP      = 3   # C  (narrow visual separator, always empty)
COL_MES_ACT  = 4   # D
COL_PCT      = 5   # E
COL_BW       = 6   # F
COL_VAR      = 7   # G
COL_INDEX    = 8   # H

FILA_INICIAL   = 1
FILAS_ENTRE_BLOQUES = 1

ANCHOS_COLUMNA = {
    "A": 31.33, "B": 14.55, "C": 2.66, "D": 14.55,
    "E": 7.44,  "F": 14.55, "G": 11.55, "H": 8.0,
}

# Also add the variance / index formulas to the 'Grand Total' row (the hand-made sheet leaves G and H empty there; False = match it).
TOTAL_INCLUYE_VARIACION = True

# --- 'Cifra Control' under the last block ---
# Compares Σ RESERVA ($) of the layouts ('Monto Layouts') with Σ 'Grand Total' of the five blocks ('Monto RDA'); 'Var' turns green when they match.
TEXTO_SIN_DATO = "n/d"               # shown when the layouts could not be read: never a false green
TOLERANCIA_CIFRA_CONTROL = 0.0       # |Var| <= this is green; 0 = the stakeholder's "the variation is zero"
FILAS_ANTES_CIFRA_CONTROL = 2        # blank rows between the last 'Grand Total' and 'Cifra Control' (as in the template)
VERDE_SEMAFORO, ROJO_SEMAFORO, AMBAR_SEMAFORO = "00B050", "C00000", "FFC000"

# Also build the two PivotTable sheets once 'Variaciones' is saved (needs Excel + pywin32; False to skip).
CONSTRUIR_COMPARATIVOS = True


# --- Styles — lifted from the stakeholder's sheet (theme colours resolved to RGB) ---
GRIS_CREACIONES = "BFBFBF"
AZUL_TITULO     = "DCE6F2"
TEAL_HEADER     = "31859C"   # headers 'Concepto' and previous month  (A, B)
VERDE_HEADER    = "00B050"   # headers current month, '%', 'B/W'      (D, E, F)
NARANJA_HEADER  = "E46C0A"   # headers '% VS <mes>' and 'INDEX'       (G, H)

FUENTE = "Calibri"
TAM    = 10

CONTABLE_2  = '_-* #,##0.00_-;\\-* #,##0.00_-;_-* "-"??_-;_-@_-'
CONTABLE_1  = '_-* #,##0.0_-;\\-* #,##0.0_-;_-* "-"??_-;_-@_-'
CONTABLE_0  = '_-* #,##0_-;\\-* #,##0_-;_-* "-"??_-;_-@_-'
PORCENTAJE  = "0.0%"
PORCENTAJE_TOTAL = "0%"

_BLANCO_NEGRITA = Font(name=FUENTE, size=TAM, bold=True, color="FFFFFF")
_NEGRO_NEGRITA  = Font(name=FUENTE, size=TAM, bold=True, color="000000")
_NEGRO_NORMAL   = Font(name=FUENTE, size=TAM, color="000000")
_CENTRADO       = Alignment(horizontal="center")
_IZQUIERDA      = Alignment(horizontal="left")

_BORDE_TOTAL = Border(top=Side(style="thin"), bottom=Side(style="double"))
_BORDE_TOTAL_CONCEPTO = Border(top=Side(style="double"))


def _relleno(rgb):
    return PatternFill(fill_type="solid", start_color=rgb, end_color=rgb)


# --- Helpers ---
def _es_nulo(valor):
    """True for None and pandas' NaN/NA: str(NaN) is 'nan', so an empty 'Mes' or 'Agrupador' would slip past the filters."""
    if valor is None:
        return True
    try:
        return bool(pd.isna(valor))
    except (TypeError, ValueError):
        return False


def _normalizar(texto):
    """Trim and upper-case, tolerating None/NaN. Used to match headers and values."""
    return "" if _es_nulo(texto) else str(texto).strip().upper()


def _parse_importe(valor):
    """'Importe ' cell -> float. A hand-maintained file also produces text ('1,234.56', '1,234.56-', '(1,234.56)', '').
    A non-empty token that is still not numeric raises, so a corrupt amount stops the run instead of understating a total."""
    if _es_nulo(valor):
        return 0.0
    if isinstance(valor, (int, float)) and not isinstance(valor, bool):
        return float(valor)

    s = str(valor).strip()
    if s in ("", "-", "+"):
        return 0.0

    negativo = False
    if s.startswith("(") and s.endswith(")"):
        negativo = True
        s = s[1:-1].strip()
    if s.endswith("-"):
        negativo = True
        s = s[:-1].strip()
    elif s.endswith("+"):
        s = s[:-1].strip()
    if s.startswith("-"):
        negativo = True
        s = s[1:].strip()
    elif s.startswith("+"):
        s = s[1:].strip()

    s = s.replace(",", "").replace(" ", "").replace("$", "")
    if s == "":
        return 0.0

    try:
        numero = float(s)
    except ValueError:
        raise ValueError(
            f"No pude convertir el importe '{valor}' a número en la columna "
            f"'{COL_IMPORTE}' de la pestaña '{HOJA_BASE}'. ¿Formato inesperado?"
        )

    return -numero if negativo else numero


def _localizar_fila_encabezado(ws):
    """1-based row of the 'Base' header: scans the first 30 rows for 'Mes' + 'Agrupador' (padding rows above it have changed)."""
    buscados = {_normalizar(COL_MES), _normalizar(COL_AGRUPADOR)}
    for fila in range(1, min(ws.max_row, 30) + 1):
        valores = {
            _normalizar(ws.cell(row=fila, column=c).value)
            for c in range(1, ws.max_column + 1)
        }
        if buscados.issubset(valores):
            return fila
    return FILA_ENCABEZADO_BASE_DEFAULT


def _resolver_columna(df, nombre):
    """Column by NORMALISED name; no positional fallback on purpose (it would silently sum the wrong data): fails loud."""
    objetivo = _normalizar(nombre)
    for columna in df.columns:
        if _normalizar(columna) == objetivo:
            return columna
    raise ValueError(
        f"No encontré la columna '{nombre}' en la pestaña '{HOJA_BASE}'. "
        f"Columnas disponibles: {[str(c) for c in df.columns]}"
    )


# --- Matching 'Agrupador' -> catalogue concept ---
def _sin_acentos(texto):
    return (
        unicodedata.normalize("NFKD", str(texto))
        .encode("ascii", "ignore")
        .decode("ascii")
    )


def _canonico(texto):
    """Comparable form of a label: no accents, upper case, punctuation as spaces, single spaces."""
    limpio = re.sub(r"[^A-Za-z0-9\s]", " ", _sin_acentos(texto).upper())
    return re.sub(r"\s+", " ", limpio).strip()


def _singular(palabra):
    """Crude Spanish de-pluralisation ('ESPACIOS'->'ESPACIO', 'PLANES'->'PLAN').
    Leaves gender alone so 'RENTA DE ESPACIO FIJA' is never mistaken for 'DESCUENTO FIJO'."""
    if len(palabra) > 4 and palabra.endswith("ES"):
        return palabra[:-2]
    if len(palabra) > 3 and palabra.endswith("S"):
        return palabra[:-1]
    return palabra


def _tokens_significativos(texto):
    return {
        _singular(p)
        for p in _canonico(texto).split()
        if p not in PALABRAS_VACIAS
    }


def emparejar_concepto(agrupador, catalogo=None, umbral=None):
    """Matches one 'Agrupador' to the catalogue in 3 passes, strictest first: (concepto | None, rule, score).
    1 'exacto' = identical once cleaned; 2 'tokens' = all meaningful words of one label are in the other; 3 'fuzzy' = similar enough (typos only).
    No match -> (None, 'sin match', best score) and the row keeps its raw name."""
    catalogo = catalogo if catalogo is not None else CONCEPTOS_VARIACIONES
    umbral   = umbral if umbral is not None else UMBRAL_SIMILITUD

    canon_agr  = _canonico(agrupador)
    tokens_agr = _tokens_significativos(agrupador)
    if not canon_agr:
        return None, "vacío", 0.0

    for concepto in catalogo:
        if _canonico(concepto) == canon_agr:
            return concepto, "exacto", 1.0

    candidatos = []
    for concepto in catalogo:
        tokens_con = _tokens_significativos(concepto)
        if tokens_con and tokens_agr and (
            tokens_con <= tokens_agr or tokens_agr <= tokens_con
        ):
            comunes = len(tokens_con & tokens_agr)
            similitud = SequenceMatcher(None, _canonico(concepto), canon_agr).ratio()
            candidatos.append((comunes, similitud, concepto))
    if candidatos:
        comunes, similitud, concepto = max(candidatos)
        return concepto, "tokens", round(similitud, 3)

    mejor, mejor_score = None, 0.0
    for concepto in catalogo:
        score = SequenceMatcher(None, _canonico(concepto), canon_agr).ratio()
        if score > mejor_score:
            mejor, mejor_score = concepto, score

    if mejor_score >= umbral:
        return mejor, "fuzzy", round(mejor_score, 3)
    return None, "sin match", round(mejor_score, 3)


def construir_mapeo_conceptos(agrupadores, catalogo=None, umbral=None):
    """Match every distinct 'Agrupador' ONCE: (mapeo {agrupador: concepto|None}, reporte), the audit trail of label -> row and rule."""
    mapeo, reporte = {}, []
    for agrupador in sorted(set(agrupadores)):
        concepto, regla, score = emparejar_concepto(agrupador, catalogo, umbral)
        mapeo[agrupador] = concepto
        reporte.append({
            "agrupador": agrupador,
            "concepto":  concepto,
            "regla":     regla,
            "score":     score,
        })
    return mapeo, reporte


# --- Matching 'CT' (channel) -> block ---
def resolver_grupo(valor, grupos=None):
    """Index (into `grupos`) of the block a channel label belongs to, or None if it matches none or MORE than one.
    Word-level rule as in the concept matching, so one function reads 'HD', 'smkt nacionales', a template title
    and a file name. Ambiguous labels ('HD NACIONALES') return None on purpose: guessing would move money silently."""
    grupos = grupos if grupos is not None else GRUPOS
    tokens = _tokens_significativos(valor)
    if not tokens:
        return None

    aciertos = [
        i for i, grupo in enumerate(grupos)
        if any(
            (alias_tokens := _tokens_significativos(alias))
            and alias_tokens <= tokens
            for alias in grupo["canales"]
        )
    ]
    return aciertos[0] if len(aciertos) == 1 else None


def asignar_grupos(df, grupos=None):
    """Add '_grupo' to `df`: the block index of each row's '_canal' (-1 if none); each DISTINCT channel is resolved once."""
    grupos = grupos if grupos is not None else GRUPOS
    resueltos = {c: resolver_grupo(c, grupos) for c in df["_canal"].unique()}

    df = df.copy()
    df["_grupo"] = df["_canal"].map(
        lambda c: -1 if resueltos[c] is None else resueltos[c]
    )
    return df


# --- Reading 'Base' ---
def leer_base(ruta_libro):
    """Reads 'Base' into a tidy DataFrame (_nfila, _mes, _agrupador, _importe, _canal, _canal_venta). Returns (df, header row, last row);
    the last row is the last one holding ANY value: the paste goes below it and refuses to paste under a footer."""
    if not os.path.exists(ruta_libro):
        raise FileNotFoundError(f"Archivo no encontrado: {ruta_libro}")

    wb = load_workbook(ruta_libro, data_only=True, read_only=True)
    if HOJA_BASE not in wb.sheetnames:
        disponibles = wb.sheetnames
        wb.close()
        raise ValueError(
            f"El archivo no tiene una pestaña llamada '{HOJA_BASE}'. "
            f"Pestañas encontradas: {disponibles}"
        )

    ws = wb[HOJA_BASE]
    fila_encabezado = _localizar_fila_encabezado(ws)

    filas = list(
        ws.iter_rows(min_row=fila_encabezado, max_row=ws.max_row, values_only=True)
    )
    wb.close()

    if len(filas) < 2:
        raise ValueError(f"La pestaña '{HOJA_BASE}' no tiene filas de datos.")

    encabezados = [
        str(h) if h is not None else f"_sin_nombre_{i}"
        for i, h in enumerate(filas[0])
    ]
    ultima_fila = fila_encabezado
    for desplazamiento in range(len(filas) - 1, 0, -1):
        if any(v is not None and str(v).strip() != "" for v in filas[desplazamiento]):
            ultima_fila = fila_encabezado + desplazamiento
            break

    df = pd.DataFrame(filas[1:], columns=encabezados)
    df = df.dropna(how="all")
    df["_nfila"] = df.index + fila_encabezado + 1

    c_mes  = _resolver_columna(df, COL_MES)
    c_agr  = _resolver_columna(df, COL_AGRUPADOR)
    c_imp  = _resolver_columna(df, COL_IMPORTE)
    c_can  = _resolver_columna(df, COL_CANAL)

    df["_mes"]        = df[c_mes].map(_normalizar)
    df["_agrupador"]  = df[c_agr].map(lambda v: "" if _es_nulo(v) else str(v).strip())
    df["_importe"]    = df[c_imp].map(_parse_importe)
    df["_canal"]      = df[c_can].map(_normalizar)
    # _canal_venta is read only so the paste can spot rows of an older paste (channel in 'Canal Venta', 'CT' blank).
    try:
        df["_canal_venta"] = df[_resolver_columna(df, COL_CANAL_VENTA)].map(_normalizar)
    except ValueError:
        df["_canal_venta"] = ""

    df = df[(df["_mes"] != "") & (df["_agrupador"] != "")]

    return df, fila_encabezado, ultima_fila


# --- Calculation ---
def calcular_matrices(df, clave_anterior, clave_actual, grupos=None,
                      catalogo=None, umbral=None):
    """Data behind the five blocks. Every 'Agrupador' is matched ONCE for the whole file (so blocks agree), then each channel's two months are summed by concept.
    Catalogue order, only concepts with activity (MOSTRAR_CONCEPTOS_SIN_MOVIMIENTO flips it); unmatched ones are appended under their raw name so a Grand Total is the real total.
    Returns (matrices, mapeo, reporte)."""
    grupos   = grupos if grupos is not None else GRUPOS
    catalogo = catalogo if catalogo is not None else CONCEPTOS_VARIACIONES

    mapeo, reporte = construir_mapeo_conceptos(df["_agrupador"], catalogo, umbral)

    if "_grupo" not in df.columns:
        df = asignar_grupos(df, grupos)
    else:
        df = df.copy()
    df["_concepto"] = df["_agrupador"].map(mapeo)

    representantes, etiquetas = {}, {}
    for agrupador, concepto in mapeo.items():
        if concepto is not None:
            etiquetas[agrupador] = concepto
        else:
            etiquetas[agrupador] = representantes.setdefault(
                _canonico(agrupador), agrupador
            )
    df["_fila"] = df["_agrupador"].map(etiquetas)

    matrices = []
    for indice, grupo in enumerate(grupos):
        sub = df[
            (df["_grupo"] == indice)
            & df["_mes"].isin([clave_anterior, clave_actual])
        ]

        if sub.empty:
            sumas = {}
        else:
            agrupado = sub.groupby(["_fila", "_mes"])["_importe"].sum()
            sumas = {clave: round(float(v), 2) for clave, v in agrupado.items()}

        con_movimiento = {fila for fila, _ in sumas}

        conceptos = [
            c for c in catalogo
            if MOSTRAR_CONCEPTOS_SIN_MOVIMIENTO or c in con_movimiento
        ]
        if AGREGAR_NO_MAPEADOS:
            conceptos += [
                fila for fila in dict.fromkeys(
                    sub.loc[sub["_concepto"].isna(), "_fila"].tolist()
                )
                if fila not in conceptos
            ]

        anterior = {c: sumas.get((c, clave_anterior), 0.0) for c in conceptos}
        actual   = {c: sumas.get((c, clave_actual),   0.0) for c in conceptos}

        matrices.append({
            "titulo":         grupo["titulo"],
            "canales":        grupo["canales"],
            "conceptos":      conceptos,
            "anterior":       anterior,
            "actual":         actual,
            "total_anterior": round(sum(anterior.values()), 2),
            "total_actual":   round(sum(actual.values()), 2),
            "no_mapeados":    sorted(
                set(sub.loc[sub["_concepto"].isna(), "_agrupador"])
            ),
        })

    return matrices, mapeo, reporte


# --- Writing the sheet ---
def _escribir_bloque(ws, fila, matriz, clave_anterior, clave_actual, anio):
    """Write one block starting at `fila`; returns (row where the NEXT block starts, row of its 'Grand Total')."""
    f_banner   = fila
    f_titulo   = fila + 1
    f_encabeza = fila + 2
    f_primera  = fila + 3
    n          = len(matriz["conceptos"])
    f_total    = f_primera + n

    celda = ws.cell(row=f_banner, column=COL_CONCEPTO, value=f"Creaciones {anio}")
    celda.fill = _relleno(GRIS_CREACIONES)
    celda.font = _NEGRO_NEGRITA

    celda = ws.cell(row=f_titulo, column=COL_CONCEPTO, value=matriz["titulo"])
    celda.fill = _relleno(AZUL_TITULO)
    celda.font = _NEGRO_NEGRITA

    encabezados = [
        (COL_CONCEPTO, "Concepto",                 TEAL_HEADER,    None),
        (COL_MES_ANT,  clave_anterior,             TEAL_HEADER,    CONTABLE_2),
        (COL_MES_ACT,  clave_actual,               VERDE_HEADER,   CONTABLE_2),
        (COL_PCT,      "%",                        VERDE_HEADER,   None),
        (COL_BW,       "B/W",                      VERDE_HEADER,   CONTABLE_2),
        (COL_VAR,      f"% VS {clave_anterior}",   NARANJA_HEADER, PORCENTAJE),
        (COL_INDEX,    "INDEX",                    NARANJA_HEADER, CONTABLE_1),
    ]
    for columna, texto, color, formato in encabezados:
        celda = ws.cell(row=f_encabeza, column=columna, value=texto)
        celda.fill = _relleno(color)
        celda.font = _BLANCO_NEGRITA
        celda.alignment = _CENTRADO
        if formato:
            celda.number_format = formato

    letra_ant, letra_act = get_column_letter(COL_MES_ANT), get_column_letter(COL_MES_ACT)
    letra_bw = get_column_letter(COL_BW)

    for i, concepto in enumerate(matriz["conceptos"]):
        f = f_primera + i

        c = ws.cell(row=f, column=COL_CONCEPTO, value=concepto)
        c.font, c.alignment = _NEGRO_NORMAL, _IZQUIERDA

        c = ws.cell(row=f, column=COL_MES_ANT, value=matriz["anterior"][concepto])
        c.font, c.number_format = _NEGRO_NORMAL, CONTABLE_2

        c = ws.cell(row=f, column=COL_SEP)
        c.font, c.number_format = _NEGRO_NORMAL, CONTABLE_0

        c = ws.cell(row=f, column=COL_MES_ACT, value=matriz["actual"][concepto])
        c.font, c.number_format = _NEGRO_NORMAL, CONTABLE_2

        # IFERROR keeps an empty block from filling the column with #DIV/0!.
        c = ws.cell(row=f, column=COL_PCT,
                    value=f"=IFERROR({letra_act}{f}/${letra_act}${f_total},0)")
        c.font, c.number_format, c.alignment = _NEGRO_NORMAL, PORCENTAJE, _CENTRADO

        # B/W keeps the stakeholder's sign: previous minus current.
        c = ws.cell(row=f, column=COL_BW,
                    value=f"={letra_ant}{f}-{letra_act}{f}")
        c.font, c.number_format = _NEGRO_NORMAL, CONTABLE_2

        c = ws.cell(row=f, column=COL_VAR,
                    value=f"=IFERROR(-{letra_bw}{f}/{letra_ant}{f},0)")
        c.font, c.number_format, c.alignment = _NEGRO_NORMAL, PORCENTAJE, _CENTRADO

        c = ws.cell(row=f, column=COL_INDEX,
                    value=f"=IFERROR(((-{letra_bw}{f}/{letra_ant}{f}*100)+100),0)")
        c.font, c.number_format, c.alignment = _NEGRO_NORMAL, CONTABLE_1, _CENTRADO

    c = ws.cell(row=f_total, column=COL_CONCEPTO, value="Grand Total")
    c.font, c.number_format, c.border = _NEGRO_NEGRITA, CONTABLE_2, _BORDE_TOTAL_CONCEPTO

    if n > 0:
        rango = lambda letra: f"{letra}{f_primera}:{letra}{f_total - 1}"
        totales = [
            (COL_MES_ANT, f"=SUM({rango(letra_ant)})", CONTABLE_2),
            (COL_MES_ACT, f"=SUM({rango(letra_act)})", CONTABLE_2),
            (COL_PCT,     f"=SUM({rango(get_column_letter(COL_PCT))})", PORCENTAJE_TOTAL),
            (COL_BW,      f"={letra_ant}{f_total}-{letra_act}{f_total}", CONTABLE_2),
        ]
        if TOTAL_INCLUYE_VARIACION:
            totales += [
                (COL_VAR,   f"=IFERROR(-{letra_bw}{f_total}/{letra_ant}{f_total},0)", PORCENTAJE),
                (COL_INDEX, f"=IFERROR(((-{letra_bw}{f_total}/{letra_ant}{f_total}*100)+100),0)", CONTABLE_1),
            ]
        for columna, formula, formato in totales:
            c = ws.cell(row=f_total, column=columna, value=formula)
            c.font, c.number_format, c.border = _NEGRO_NEGRITA, formato, _BORDE_TOTAL
            if columna in (COL_PCT, COL_VAR, COL_INDEX):
                c.alignment = _CENTRADO
    else:
        for columna in (COL_MES_ANT, COL_MES_ACT, COL_BW):
            c = ws.cell(row=f_total, column=columna, value=0)
            c.font, c.number_format, c.border = _NEGRO_NEGRITA, CONTABLE_2, _BORDE_TOTAL

    return f_total + 1 + FILAS_ENTRE_BLOQUES, f_total


# --- Cifra Control ---
def calcular_cifra_control(matrices, archivos, clave_actual, grupos=None, motivo=None):
    """Σ RESERVA ($) of the layouts (rows of `clave_actual`) vs Σ 'Grand Total' of the blocks, in total and per channel.
    `archivos` = leer_template() dicts, or None when they could not be read (`motivo` says why): 'layouts' is then None and
    the sheet shows 'n/d', never a false green. 'var' = layouts - rda; 'cuadra' = |var| within TOLERANCIA_CIFRA_CONTROL."""
    grupos = grupos if grupos is not None else GRUPOS
    rda_por_bloque = [m["total_actual"] for m in matrices]
    rda = round(sum(rda_por_bloque), 2)

    if archivos is None:
        return {"layouts": None, "rda": rda, "var": None, "cuadra": None, "por_canal": [],
                "motivo": motivo or "No se eligieron templates."}

    layouts_por_grupo = {}
    for archivo in archivos:
        suma = sum(f["valores"]["Importe"] for f in archivo["filas"] if f["valores"]["Mes"] == clave_actual)
        layouts_por_grupo[archivo["grupo"]] = layouts_por_grupo.get(archivo["grupo"], 0.0) + suma

    por_canal = []
    for indice, rda_bloque in enumerate(rda_por_bloque):
        layouts_bloque = layouts_por_grupo.get(indice)
        por_canal.append({
            "canal":    grupos[indice]["canal"],
            "layouts":  None if layouts_bloque is None else round(layouts_bloque, 2),
            "rda":      rda_bloque,
            "var":      round((layouts_bloque or 0.0) - rda_bloque, 2),
        })

    layouts = round(sum(layouts_por_grupo.values()), 2)
    var = round(layouts - rda, 2)
    return {"layouts": layouts, "rda": rda, "var": var, "cuadra": abs(var) <= TOLERANCIA_CIFRA_CONTROL,
            "por_canal": por_canal, "motivo": None}


def _escribir_cifra_control(ws, fila, filas_total, control):
    """Cifra Control from `fila`: Monto Layouts (a value), Monto RDA (Σ of the blocks' 'Grand Total' of the current
    month, live), Var, and a traffic light on Var that stays live. Returns the cells used."""
    f_layouts, f_rda, f_var = fila + 1, fila + 2, fila + 3
    letra = get_column_letter(COL_MES_ACT)

    ws.cell(row=fila, column=COL_CONCEPTO, value="Cifra Control").font = _NEGRO_NEGRITA
    ws.cell(row=f_layouts, column=COL_CONCEPTO,
            value=TEXTO_SIN_DATO if control["layouts"] is None else control["layouts"])
    formula_rda = "=" + "+".join(f"{letra}{f}" for f in filas_total)
    ws.cell(row=f_rda, column=COL_CONCEPTO, value=formula_rda)
    formula_var = f'=IFERROR(ROUND(A{f_layouts}-A{f_rda},2),"{TEXTO_SIN_DATO}")'
    ws.cell(row=f_var, column=COL_CONCEPTO, value=formula_var)

    for f, formato, etiqueta in ((f_layouts, CONTABLE_2, "Monto Layouts"), (f_rda, CONTABLE_2, "Monto RDA"),
                                 (f_var, "#,##0.00", "Var")):
        celda = ws.cell(row=f, column=COL_CONCEPTO)
        celda.font, celda.number_format, celda.alignment = _NEGRO_NORMAL, formato, Alignment(horizontal="right")
        ws.cell(row=f, column=COL_MES_ANT, value=etiqueta).font = _NEGRO_NORMAL

    ref, tol = f"$A${f_var}", repr(float(TOLERANCIA_CIFRA_CONTROL))
    semaforo = (
        (f"NOT(ISNUMBER({ref}))",                         AMBAR_SEMAFORO, "000000"),
        (f"AND(ISNUMBER({ref}),ABS({ref})<={tol})",       VERDE_SEMAFORO, "FFFFFF"),
        (f"AND(ISNUMBER({ref}),ABS({ref})>{tol})",        ROJO_SEMAFORO,  "FFFFFF"),
    )
    for condicion, fondo, texto in semaforo:
        ws.conditional_formatting.add(
            f"A{f_var}:B{f_var}",
            FormulaRule(formula=[condicion], fill=_relleno(fondo),
                        font=Font(bold=True, color=texto), stopIfTrue=True),
        )

    return {"titulo": f"A{fila}", "layouts": f"A{f_layouts}", "rda": f"A{f_rda}", "var": f"A{f_var}",
            "formula_rda": formula_rda, "formula_var": formula_var}


def verificar_cifra_control(ruta, control):
    """Re-open the SAVED file and check the Cifra Control cells hold what was meant (RuntimeError otherwise)."""
    celdas = control["celdas"]
    wb = load_workbook(ruta, read_only=True, data_only=False)
    try:
        ws = wb[HOJA_VARIACIONES]
        leido = {}
        for clave in ("layouts", "rda", "var"):
            fila = int(celdas[clave][1:])
            leido[clave] = next(ws.iter_rows(min_row=fila, max_row=fila, min_col=1, max_col=1,
                                             values_only=True))[0]
    finally:
        wb.close()

    esperado = TEXTO_SIN_DATO if control["layouts"] is None else control["layouts"]
    if isinstance(esperado, str):
        coincide = leido["layouts"] == esperado
    else:
        coincide = (isinstance(leido["layouts"], (int, float)) and not isinstance(leido["layouts"], bool)
                    and math.isclose(leido["layouts"], esperado, rel_tol=1e-12, abs_tol=1e-9))
    if not coincide:
        raise RuntimeError(
            f"Verificación fallida: Monto Layouts leído {leido['layouts']!r}, esperaba {esperado!r}.")
    for clave in ("rda", "var"):
        if leido[clave] != celdas[f"formula_{clave}"]:
            raise RuntimeError(
                f"Verificación fallida: la fórmula de {clave.upper()} quedó {leido[clave]!r}, "
                f"esperaba {celdas[f'formula_{clave}']!r}."
            )


def escribir_variaciones(wb, matrices, clave_anterior, clave_actual, control=None):
    """Drop any existing 'Variaciones' sheet and rebuild it in its original tab position. With `control` (see
    calcular_cifra_control) the Cifra Control goes under the last block and its cells are stored in control['celdas']."""
    posicion = None
    if HOJA_VARIACIONES in wb.sheetnames:
        posicion = wb.sheetnames.index(HOJA_VARIACIONES)
        del wb[HOJA_VARIACIONES]

    ws = wb.create_sheet(HOJA_VARIACIONES, posicion)

    anio = parse_clave_mes(clave_actual).year
    fila = FILA_INICIAL
    filas_total = []
    for matriz in matrices:
        fila, f_total = _escribir_bloque(ws, fila, matriz, clave_anterior, clave_actual, anio)
        filas_total.append(f_total)

    if control is not None:
        control["celdas"] = _escribir_cifra_control(
            ws, filas_total[-1] + 1 + FILAS_ANTES_CIFRA_CONTROL, filas_total, control)

    for letra, ancho in ANCHOS_COLUMNA.items():
        ws.column_dimensions[letra].width = ancho

    return ws


# --- Main entry point ---
def construir_variaciones(
    ruta_libro,
    ruta_salida=None,
    mes=None,
    grupos=None,
    sobrescribir_original=False,
    con_comparativos=None,
    callback_status=None,
    templates=None,
    layouts_control=None,
):
    """Builds 'Variaciones', optionally pasting `templates` into 'Base' first (nothing is written if a template fails validation). `mes`: None = current month, 'M07-26' re-runs a past one. Writes a COPY unless `sobrescribir_original`.
    Returns a dict: ruta, months, filas_base, blocks, totals, 'pegado' (paste summary or None) and 'cifra_control' (layouts vs RDA)."""
    def update_status(mensaje):
        if callback_status:
            callback_status(mensaje)

    if con_comparativos is None:
        con_comparativos = CONSTRUIR_COMPARATIVOS

    if templates and sobrescribir_original:
        raise ValueError(
            "Pegar los templates de Reservas Manuales sólo se permite sobre una "
            "COPIA (sobrescribir_original=False)."
        )

    clave_anterior, clave_actual = claves_mes_actual_y_anterior(mes)
    update_status(
        f"📅 Comparando {etiqueta_mes_es(clave_anterior)} vs "
        f"{etiqueta_mes_es(clave_actual)}  ({clave_anterior} → {clave_actual})"
    )

    update_status(f"📄 Leyendo la pestaña '{HOJA_BASE}'...")
    df, fila_encabezado, ultima_fila = leer_base(ruta_libro)

    plan = None
    if templates:
        from paste_reserve_templates import aplicar_plan_a_df, planificar_pegado

        update_status(f"📥 Revisando {len(templates)} template(s) de Reservas Manuales...")
        plan = planificar_pegado(
            df, fila_encabezado, ultima_fila, templates, clave_actual, grupos,
        )
        df = aplicar_plan_a_df(df, plan)
        for aviso in plan["advertencias"]:
            update_status(f"⚠️ {aviso}")

    df = asignar_grupos(df, grupos)

    update_status("🧮 Calculando las cinco matrices...")
    matrices, mapeo, reporte = calcular_matrices(df, clave_anterior, clave_actual, grupos)

    huerfanas = df[(df["_grupo"] == -1) & df["_mes"].isin([clave_anterior, clave_actual])]
    canales_sin_bloque = [
        f"{canal or '(vacío)'} — {int(n)} fila(s), Σ {suma:,.2f}"
        for canal, (n, suma) in huerfanas.groupby("_canal")["_importe"].agg(["size", "sum"]).iterrows()
    ]

    no_mapeados = sorted({r["agrupador"] for r in reporte if r["concepto"] is None})
    if no_mapeados:
        update_status(
            f"⚠️ {len(no_mapeados)} valor(es) de 'Agrupador' no empataron con el "
            f"catálogo y salen con su nombre original: {', '.join(no_mapeados)}"
        )

    archivos_control, motivo_control = None, None
    if plan:
        archivos_control = plan["archivos"]
    elif layouts_control:
        from paste_reserve_templates import leer_layouts_control

        try:
            archivos_control = leer_layouts_control(layouts_control, clave_actual, grupos)
        except Exception as e:
            motivo_control = f"No se pudieron leer los layouts: {e}"
            update_status(f"⚠️ Cifra Control sin layouts. {motivo_control}")
    control = calcular_cifra_control(matrices, archivos_control, clave_actual, grupos, motivo_control)

    if sobrescribir_original:
        ruta_final = ruta_libro
    else:
        if not ruta_salida:
            ruta_salida = carpeta_output_desde_input(os.path.dirname(os.path.abspath(ruta_libro)))
        os.makedirs(ruta_salida, exist_ok=True)
        base = os.path.splitext(os.path.basename(ruta_libro))[0]
        ruta_final = os.path.join(ruta_salida, f"{base}_Variaciones_{clave_actual}.xlsx")
        shutil.copy2(ruta_libro, ruta_final)

    pegado = None
    try:
        wb = load_workbook(ruta_final)
        try:
            info_escritura = None
            if plan:
                from paste_reserve_templates import aplicar_plan_a_libro

                update_status(f"📥 Pegando los templates en la pestaña '{HOJA_BASE}'...")
                info_escritura = aplicar_plan_a_libro(wb, plan)

            update_status(f"🎨 Escribiendo la pestaña '{HOJA_VARIACIONES}'...")
            escribir_variaciones(wb, matrices, clave_anterior, clave_actual, control)
            wb.save(ruta_final)
        finally:
            wb.close()

        verificar_cifra_control(ruta_final, control)

        if plan:
            from paste_reserve_templates import resumir_pegado, verificar_pegado

            update_status("🔎 Verificando lo pegado contra los templates...")
            verificar_pegado(ruta_final, plan, info_escritura)
            pegado = resumir_pegado(plan, info_escritura)
    except Exception:
        if not sobrescribir_original:
            try:
                os.remove(ruta_final)
            except OSError:
                pass
        raise

    comparativos, comparativos_error = None, None
    if con_comparativos:
        try:
            from build_comparison_pivots import construir_comparativos

            comparativos = construir_comparativos(
                ruta_final, mes=mes, callback_status=callback_status,
            )
        except Exception as e:
            # Deliberately broad: 'Variaciones' is already saved, so a failure here must downgrade to a warning, not discard it.
            comparativos_error = str(e)
            update_status(f"⚠️ No pude crear las tablas dinámicas: {e}")

    if control["cuadra"] is False:
        update_status(
            f"🔴 Cifra Control NO cuadra: layouts {control['layouts']:,.2f} vs RDA {control['rda']:,.2f} "
            f"(Var {control['var']:,.2f})"
        )
    elif control["cuadra"] is None:
        update_status(f"🟡 Cifra Control sin dato: {control['motivo']}")
    else:
        update_status("🟢 Cifra Control cuadra (Var = 0)")

    update_status("✅ Consolidación completada")

    return {
        "ruta":             ruta_final,
        "mes_anterior":     clave_anterior,
        "mes_actual":       clave_actual,
        "filas_base":       len(df),
        "fila_encabezado":  fila_encabezado,
        "bloques":          len(matrices),
        "conceptos_por_bloque": {m["titulo"]: len(m["conceptos"]) for m in matrices},
        "total_anterior":   round(sum(m["total_anterior"] for m in matrices), 2),
        "total_actual":     round(sum(m["total_actual"] for m in matrices), 2),
        "mapeo_conceptos":  reporte,
        "conceptos_no_mapeados": no_mapeados,
        "comparativos":         comparativos,
        "comparativos_error":   comparativos_error,
        "canales_sin_bloque":   canales_sin_bloque,
        "pegado":               pegado,
        "cifra_control":        control,
    }


# --- Standalone run: python build_variations_sheet.py ---
if __name__ == "__main__":
    print("=== Prueba de consolidación 'Variaciones' (standalone) ===")
    ruta = input("Ruta del archivo de Reservas (.xlsx): ").strip().strip('"')
    mes_txt = input("Mes a correr [Enter = hoy, o p.ej. M07-26]: ").strip() or None
    rutas_txt = input("Templates de Reservas Manuales, separados por ';' [Enter = ninguno]: ")
    templates_txt = [r.strip().strip('"') for r in rutas_txt.split(";") if r.strip()]

    try:
        resumen = construir_variaciones(
            ruta, mes=mes_txt, callback_status=print, templates=templates_txt or None,
        )
        print("\n🎉 LISTO 🎉")
        for clave, valor in resumen.items():
            print(f"  {clave:<22}: {valor}")
    except Exception as e:
        print(f"❌ Error durante la consolidación: {e}")
        raise
