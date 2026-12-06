"""RDA Pólizas D&A — Comparativos: builds 'Comparativo BU Mes' and 'Comparativo Agrupador Mes', each with TWO REAL Excel
PivotTables stacked (top: last year's months, bottom: current year's): Σ Importe by BU / Agrupador x Mes, grand totals on,
quarter colours, dotted grid and, under the current year, the %, B/W, % VS YAGO and INDEX rows of every BU / Agrupador.
Uses win32com because openpyxl cannot CREATE a pivot cache; it runs LAST and OPTIONALLY on the file openpyxl already saved
(never the other way round: an openpyxl round-trip loses a fresh pivot cache). No Excel/pywin32 -> reported as skipped.
"""

import math
import os
from datetime import datetime

from openpyxl.utils import get_column_letter

from utils import (
    abrir_excel,
    carpeta_output_desde_input,
    cerrar_excel,
    clave_mes,
    error_de_excel,
    hoja_por_nombre,
    norm_texto,
    parse_clave_mes,
)

# Excel COM constants as plain numbers: win32com.client.constants breaks inside a PyInstaller .exe.
XL_UP           = -4162
XL_DATABASE     = 1       # xlDatabase          (source is a worksheet range)
XL_ROW_FIELD    = 1
XL_COLUMN_FIELD = 2
XL_SUM          = -4157
XL_ASCENDING    = 1
XL_TABULAR_ROW  = 1       # xlTabularRow        (row field shown in its own column)
XL_CENTER       = -4108   # xlCenter
XL_DOT          = -4118   # xlDot                (dotted line style)
XL_BORDES_EXTERNOS   = (7, 8, 9, 10)   # xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight
XL_INSIDE_VERTICAL   = 11
XL_INSIDE_HORIZONTAL = 12


# --- Sheets and source columns ---
HOJA_BASE = "Base"

HOJA_COMPARATIVO_BU        = "Comparativo BU Mes"
HOJA_COMPARATIVO_AGRUPADOR = "Comparativo Agrupador Mes"

# Headers as they read in 'Base', matched by NORMALISED name ('Importe ' ships with a trailing space).
COL_MES       = "Mes"
COL_BU        = "BU"
COL_AGRUPADOR = "Agrupador"
COL_IMPORTE   = "Importe"

# The 'Base' header row is detected by 'Mes' + 'Agrupador' (padding rows above it have changed); this is only the fallback.
FILA_ENCABEZADO_BASE_DEFAULT = 7

# How far to look when hunting for the header row / reading the header itself.
MAX_FILAS_BUSQUEDA   = 30
MAX_COLUMNAS_LECTURA = 40

# Upper bound on the source range, so a corrupt sheet cannot build a pivot cache over a million rows.
MAX_FILAS = 200_000

# The two sheets to build: (sheet name, heading, row field, pivot name prefix).
COMPARATIVOS = [
    (HOJA_COMPARATIVO_BU,        "Comparativo BU vs Mes",        COL_BU,        "ptComparativoBU"),
    (HOJA_COMPARATIVO_AGRUPADOR, "Comparativo Agrupador vs Mes", COL_AGRUPADOR, "ptComparativoAgrupador"),
]


# --- Layout ---
FILA_ENCABEZADO_HOJA = 1   # sheet heading
FILA_PRIMERA_TABLA   = 4   # first pivot lands here; its banner goes one row above
FILAS_ENTRE_TABLAS   = 3   # blank rows between one pivot's last row and the next banner

ANCHO_COLUMNA_A = 31.33    # same as the 'Concepto' column of 'Variaciones'
MARGEN_ANCHO         = 2    # breathing room added to each auto-fitted value column
ANCHO_MINIMO_VALORES = 14

# Caption of the value field: must differ from the source field name ('Importe '), or Excel rejects it.
NOMBRE_CAMPO_VALOR = "Suma de Importe"

# Banner above each pivot. Same wording as the 'Variaciones' sheet.
TITULO_TABLA = "Creaciones {anio}"


# Per row item (BU or Agrupador), under the current-year pivot (same layout as the stakeholder's template): label row, these 4 rows
# (grouped in Excel), one blank row. FILAS_ANTES_ANALISIS blank rows separate the pivot's Grand Total from the first label.
ETIQUETAS_ANALISIS   = ("%", "B/W", "% VS YAGO", "INDEX")
FILAS_ANTES_ANALISIS = 1
FILAS_POR_BLOQUE     = 1 + len(ETIQUETAS_ANALISIS) + 1
TEXTO_SIN_ETIQUETA   = "(en blanco)"
TOLERANCIA_ANALISIS  = 1e-6    # relative; amounts also get an absolute 0.01 (cents)

# --- Styles — same palette as the 'Variaciones' sheet ---
GRIS_CREACIONES = "BFBFBF"   # banner above each pivot
AZUL_TITULO     = "DCE6F2"   # sheet heading

FUENTE = "Calibri"
TAM    = 10
NEGRO  = "000000"   # month cells and grid

# No '*' fill character (the accounting format has one): Excel ignores centring on a cell whose format pads it.
NUMERO_2   = '#,##0.00;-#,##0.00;"-"'
PORCENTAJE = "0.0%"
NUMERO_1   = '#,##0.0;-#,##0.0;"-"'

# One soft colour per calendar quarter (Q1..Q4) for the month columns of the two pivots.
COLORES_Q = {1: "DDEBF7", 2: "E2EFDA", 3: "FFF2CC", 4: "FCE4D6"}

# Built-in PivotTable style (None = Excel's default); an unknown name is ignored: cosmetics must never kill a run.
ESTILO_TABLA = "PivotStyleMedium9"


def _color_excel(rgb_hex):
    """'DCE6F2' -> the integer Interior.Color expects: Excel stores colours as BGR, not RGB."""
    r = int(rgb_hex[0:2], 16)
    g = int(rgb_hex[2:4], 16)
    b = int(rgb_hex[4:6], 16)
    return r + (g << 8) + (b << 16)


# --- Reading the 'Base' sheet through COM ---
def _bloque(ws, fila1, col1, fila2, col2):
    """Read a rectangle in ONE COM call as a list of rows (1x1 and 1xN ranges come back collapsed, so shapes are normalised)."""
    valores = ws.Range(ws.Cells(fila1, col1), ws.Cells(fila2, col2)).Value

    if valores is None:
        return [[None] * (col2 - col1 + 1)]
    if not isinstance(valores, tuple):          # single cell
        return [[valores]]
    if valores and not isinstance(valores[0], tuple):   # single row
        return [list(valores)]
    return [list(fila) for fila in valores]


def _localizar_fila_encabezado(ws):
    """1-based header row of 'Base': scans the top of the sheet for 'Mes' + 'Agrupador' (same trick as the openpyxl side)."""
    buscados = {norm_texto(COL_MES), norm_texto(COL_AGRUPADOR)}
    filas = _bloque(ws, 1, 1, MAX_FILAS_BUSQUEDA, MAX_COLUMNAS_LECTURA)

    for desplazamiento, fila in enumerate(filas):
        if buscados <= {norm_texto(v) for v in fila}:
            return desplazamiento + 1
    return FILA_ENCABEZADO_BASE_DEFAULT


def _encabezados(ws, fila_encabezado):
    """CONTIGUOUS header names of 'Base', left to right, stopping at the first empty one: the real file has a data column
    with NO header, and a pivot cache refuses a range with a blank header."""
    fila = _bloque(ws, fila_encabezado, 1, fila_encabezado, MAX_COLUMNAS_LECTURA)[0]

    encabezados = []
    for valor in fila:
        if valor is None or str(valor).strip() == "":
            break
        encabezados.append(str(valor))
    return encabezados


def _indice_columna(encabezados, nombre):
    """1-based position of a column in `encabezados` (normalised name); fails loud: a guessed index builds a pivot over the wrong column."""
    objetivo = norm_texto(nombre)
    for i, encabezado in enumerate(encabezados, start=1):
        if norm_texto(encabezado) == objetivo:
            return i
    raise ValueError(
        f"No encontré la columna '{nombre}' en la pestaña '{HOJA_BASE}'.\n\n"
        f"Columnas encontradas: {encabezados}"
    )


def _ultima_fila(ws, fila_inicio, columnas_piloto):
    """Last row of 'Base' with data: walks up from End(xlUp) over three pilot columns, keeping the highest (a blank 'BU' must not chop the table)."""
    mejor = None
    for columna in columnas_piloto:
        fila = ws.Cells(ws.Rows.Count, columna).End(XL_UP).Row
        while fila >= fila_inicio:
            valor = ws.Cells(fila, columna).Value
            if valor is not None and str(valor).strip() != "":
                break
            fila -= 1
        if fila >= fila_inicio:
            mejor = fila if mejor is None else max(mejor, fila)

    if mejor is None:
        return None
    return min(mejor, fila_inicio + MAX_FILAS - 1)


def _meses_por_anio(ws, fila_inicio, fila_fin, columna_mes):
    """{año: [month keys, sorted]} from the 'Mes' column; keys that do not parse land under None, are never shown in a pivot, and are reported."""
    valores = _bloque(ws, fila_inicio, columna_mes, fila_fin, columna_mes)

    por_anio = {}
    for fila in valores:
        valor = fila[0]
        if valor is None or str(valor).strip() == "":
            continue
        clave = str(valor).strip().upper()
        try:
            anio = parse_clave_mes(clave).year
        except ValueError:
            anio = None
        por_anio.setdefault(anio, set()).add(clave)

    return {anio: sorted(claves) for anio, claves in por_anio.items()}


# --- Building one PivotTable ---
def _nombres_de_tablas(wb):
    """Every PivotTable name already in the workbook (they must be unique)."""
    nombres = set()
    for ws in wb.Worksheets:
        try:
            for pt in ws.PivotTables():
                nombres.add(str(pt.Name))
        except Exception:
            # A sheet with no pivots (or a chart sheet) has nothing to add.
            pass
    return nombres


def _nombre_libre(base, ocupados):
    """'ptComparativoBU_2026' or the first free '..._2', '..._3' if it is taken."""
    nombre, i = base, 1
    while nombre in ocupados:
        i += 1
        nombre = f"{base}_{i}"
    ocupados.add(nombre)
    return nombre


def _campos(pt):
    """{normalised field name: real field name} for one PivotTable."""
    return {norm_texto(campo.Name): str(campo.Name) for campo in pt.PivotFields()}


def _filtrar_meses(campo, meses_visibles):
    """Leave only `meses_visibles` showing on 'Mes'. Show the wanted items FIRST, hide the rest after (Excel refuses a field
    with zero visible items), and drive PivotItem OBJECTS, not names (a name lookup can be misread)."""
    items = list(campo.PivotItems())
    visibles = set(meses_visibles)

    for item in items:
        if str(item.Name) in visibles and not item.Visible:
            item.Visible = True
    for item in items:
        if str(item.Name) not in visibles and item.Visible:
            item.Visible = False


def _crear_tabla(cache, ws, fila, nombre_tabla, campo_fila, meses_visibles):
    """Create one PivotTable at row `fila`, column A, and return it. ManualUpdate is on for the whole build:
    otherwise Excel recalculates after every property touched, the difference between a blink and several seconds."""
    destino = f"'{ws.Name}'!R{fila}C1"
    pt = cache.CreatePivotTable(TableDestination=destino, TableName=nombre_tabla)

    pt.ManualUpdate = True
    try:
        campos = _campos(pt)

        c_fila = pt.PivotFields(campos[norm_texto(campo_fila)])
        c_fila.Orientation = XL_ROW_FIELD
        c_fila.Position = 1

        c_mes = pt.PivotFields(campos[norm_texto(COL_MES)])
        c_mes.Orientation = XL_COLUMN_FIELD
        c_mes.Position = 1

        valor = pt.AddDataField(
            pt.PivotFields(campos[norm_texto(COL_IMPORTE)]),
            NOMBRE_CAMPO_VALOR,
            XL_SUM,
        )
        valor.NumberFormat = NUMERO_2

        _filtrar_meses(c_mes, meses_visibles)

        # 'Mes' is text, so an A-Z sort of ONE year's keys is chronological (M01 < ... < M12); mixing years would break it.
        c_mes.AutoSort(XL_ASCENDING, c_mes.Name)

        pt.RowGrand    = True   # 'Grand Total' COLUMN on the right  (year per row)
        pt.ColumnGrand = True   # 'Grand Total' ROW at the bottom    (total per month)
        pt.RowAxisLayout(XL_TABULAR_ROW)

        if ESTILO_TABLA:
            try:
                pt.TableStyle2 = ESTILO_TABLA
            except Exception:
                pass   # unknown style name in this Excel build — cosmetic only
        try:
            pt.HasAutoFormat = False   # a refresh must not shrink the column widths set by _ajustar_anchos
        except Exception:
            pass       # cosmetic only
    finally:
        # Always hand the pivot back in auto-update mode: a workbook saved with ManualUpdate on opens with a pivot that never refreshes.
        pt.ManualUpdate = False

    return pt


def _banner(ws, fila, texto, color, tam=TAM):
    """Write one of the coloured title cells above a pivot."""
    celda = ws.Cells(fila, 1)
    celda.Value = texto
    celda.Font.Name = FUENTE
    celda.Font.Size = tam
    celda.Font.Bold = True
    celda.Interior.Color = _color_excel(color)
    return celda


def _preparar_hoja(wb, nombre):
    """Drop the sheet if present and recreate it in the SAME tab position, so re-runs do not shuffle the tabs."""
    posicion = None
    for i in range(1, wb.Worksheets.Count + 1):
        if str(wb.Worksheets(i).Name) == nombre:
            posicion = i
            wb.Worksheets(i).Delete()   # DisplayAlerts is already off
            break

    if posicion is not None and posicion <= wb.Worksheets.Count:
        ws = wb.Worksheets.Add(Before=wb.Worksheets(posicion))
    else:
        ws = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))

    ws.Name = nombre
    return ws


# --- Analysis rows and quarter colours (pure planning first, COM writing after) ---
def _clave_o_none(valor):
    """Month key of a pivot header cell, or None when it is not one ('Grand Total', 'Mes', ...)."""
    if not isinstance(valor, str):
        return None
    try:
        return clave_mes(parse_clave_mes(valor))
    except ValueError:
        return None


def _numero(valor, donde):
    """Pivot data cell -> float (empty = 0). Anything else (text, error) is refused: it would poison every formula."""
    if valor is None:
        return 0.0
    if isinstance(valor, bool) or not isinstance(valor, (int, float)):
        raise ValueError(f"Valor no numérico en {donde}: {valor!r}.")
    return float(valor)


def leer_geometria(valores, fila0, col0):
    """Parse the values of a pivot's TableRange2 (top-left at fila0/col0) WITHOUT trusting any localised text:
    the month header row is the first one holding month keys, the last row is the Grand Total row (ColumnGrand), the last
    column the Grand Total column. Returns rows/columns by label and the numbers, for formulas and for the check."""
    if len(valores) < 3 or min(len(f) for f in valores) < 3:
        raise ValueError("La tabla dinámica es demasiado pequeña para analizarla.")

    cabecera, meses = None, {}
    for i, fila in enumerate(valores[:-1]):
        meses = {}
        for j in range(1, len(fila) - 1):
            clave = _clave_o_none(fila[j])
            if clave is not None:
                meses[clave] = col0 + j
        if meses:
            cabecera = i
            break
    if cabecera is None or cabecera + 2 > len(valores) - 1:
        raise ValueError("No encontré la fila de meses de la tabla dinámica.")

    filas, orden, datos, crudas = {}, [], {}, {}
    for i in range(cabecera + 1, len(valores) - 1):
        crudo = valores[i][0]
        vacia = crudo is None or (isinstance(crudo, str) and crudo.strip() == "")
        if vacia:
            etiqueta = TEXTO_SIN_ETIQUETA
        else:       # a number and a text that read alike are two different pivot items
            etiqueta = crudo if isinstance(crudo, str) else f"{crudo} (número)"
        if etiqueta in filas:
            raise ValueError(f"La etiqueta '{etiqueta}' se repite en la tabla dinámica.")
        filas[etiqueta] = fila0 + i
        crudas[etiqueta] = None if vacia else crudo      # None = the label cell is empty: written as text, not linked
        orden.append(etiqueta)
        for clave, col in meses.items():
            datos[(etiqueta, clave)] = _numero(valores[i][col - col0], f"{etiqueta} / {clave}")

    gt = {clave: _numero(valores[-1][col - col0], f"Grand Total / {clave}") for clave, col in meses.items()}
    return {
        "col0": col0, "fila_cabecera": fila0 + cabecera, "fila_gt": fila0 + len(valores) - 1,
        "meses": meses, "filas": filas, "orden": orden, "crudas": crudas, "valores": datos, "gt": gt,
    }


def _clave_anio_anterior(clave):
    """'M10-26' -> 'M10-25'."""
    fecha = parse_clave_mes(clave)
    return clave_mes(fecha.replace(year=fecha.year - 1))


def planear_analisis(prev, cur, fila_inicio):
    """Rows of the analysis under the current-year pivot, one block per row item (the current year's first, then the ones
    only last year had, so the B/W of every month adds up to the pivots' difference). Cells point at the pivot cells of
    the SAME item and the SAME month (matched by label and key, never by position); a missing counterpart is 0.
    Returns {'filas': [spec], 'grupos': [(first, last)], 'fila_fin', 'columnas'}; a spec is one row of cells with
    its formulas AND the value they must give (computed here from the pivot numbers, to check Excel's answer)."""
    meses = sorted(cur["meses"].items(), key=lambda par: par[1])
    orden = list(cur["orden"]) + [e for e in prev["orden"] if e not in cur["filas"]]
    col_etiqueta = get_column_letter(cur["col0"])

    filas, grupos = [], []
    fila = fila_inicio
    for etiqueta in orden:
        en_cur, en_prev = etiqueta in cur["filas"], etiqueta in prev["filas"]
        fuente = cur if en_cur else prev
        if fuente["crudas"][etiqueta] is None:
            filas.append({"fila": fila, "col": cur["col0"], "tipo": "texto", "formulas": [etiqueta],
                          "esperado": [etiqueta], "formato": None, "negrita": False, "rol": "etiqueta"})
        else:
            filas.append({"fila": fila, "col": cur["col0"], "tipo": "formula",
                          "formulas": [f"={col_etiqueta}{fuente['filas'][etiqueta]}"],
                          "esperado": [fuente["crudas"][etiqueta]], "formato": None, "negrita": False,
                          "rol": "etiqueta"})

        f_pct, f_bw, f_vs, f_idx = fila + 1, fila + 2, fila + 3, fila + 4
        pct, bw, vs, idx = ([], [], [], [])
        esp_pct, esp_bw, esp_vs, esp_idx = ([], [], [], [])
        for clave, col in meses:
            c = get_column_letter(col)
            clave_prev = _clave_anio_anterior(clave)
            ref_cur = f"{c}{cur['filas'][etiqueta]}" if en_cur else "0"
            ref_prev = (f"{get_column_letter(prev['meses'][clave_prev])}{prev['filas'][etiqueta]}"
                        if en_prev and clave_prev in prev["meses"] else "0")
            ref_gt = f"{c}{cur['fila_gt']}"
            # Same arithmetic as the stakeholder's template: B/W = last year - this year.
            pct.append(f"=IFERROR({ref_cur}/{ref_gt},0)")
            bw.append(f"={ref_prev}-{ref_cur}")
            vs.append(f"=IFERROR(-{c}{f_bw}/{ref_prev},0)")
            idx.append(f"=IFERROR(((-{c}{f_bw}/{ref_prev}*100)+100),0)")

            v_cur = cur["valores"].get((etiqueta, clave), 0.0) if en_cur else 0.0
            v_prev = prev["valores"].get((etiqueta, clave_prev), 0.0) if en_prev else 0.0
            gt = cur["gt"].get(clave, 0.0)
            diferencia = v_prev - v_cur
            esp_pct.append(v_cur / gt if gt else 0.0)
            esp_bw.append(diferencia)
            esp_vs.append(-diferencia / v_prev if v_prev else 0.0)
            esp_idx.append((-diferencia / v_prev * 100) + 100 if v_prev else 0.0)

        col1 = cur["col0"] + 1
        for f, rol, etiq, formulas, esperado, formato in (
            (f_pct, "pct", ETIQUETAS_ANALISIS[0], pct, esp_pct, PORCENTAJE),
            (f_bw,  "bw",  ETIQUETAS_ANALISIS[1], bw,  esp_bw,  NUMERO_2),
            (f_vs,  "vs",  ETIQUETAS_ANALISIS[2], vs,  esp_vs,  PORCENTAJE),
            (f_idx, "idx", ETIQUETAS_ANALISIS[3], idx, esp_idx, NUMERO_1),
        ):
            filas.append({"fila": f, "col": cur["col0"], "tipo": "texto", "formulas": [etiq],
                          "esperado": [etiq], "formato": None, "negrita": True, "rol": "rotulo"})
            filas.append({"fila": f, "col": col1, "tipo": "formula", "formulas": formulas,
                          "esperado": esperado, "formato": formato, "negrita": False, "rol": rol})
        grupos.append((f_pct, f_idx))
        fila += FILAS_POR_BLOQUE

    return {"filas": filas, "grupos": grupos, "fila_fin": fila - 2, "fila_inicio": fila_inicio,
            "columnas": [col for _, col in meses], "meses": [clave for clave, _ in meses],
            "elementos": len(orden)}


def revisar_cuadre(plan, prev, cur):
    """Σ B/W of every month must equal last year's Grand Total minus this year's: the check that no row item was
    dropped or counted twice. Returns a list of problems (empty = fine)."""
    problemas = []
    for posicion, clave in enumerate(plan["meses"]):
        suma = 0.0
        for spec in plan["filas"]:
            if spec["rol"] == "bw":
                suma += spec["esperado"][posicion]
        esperado = prev["gt"].get(_clave_anio_anterior(clave), 0.0) - cur["gt"].get(clave, 0.0)
        if not math.isclose(suma, esperado, rel_tol=TOLERANCIA_ANALISIS, abs_tol=0.01):
            problemas.append(f"{clave}: Σ B/W {suma:,.2f} ≠ Grand Total año anterior − actual {esperado:,.2f}")
    return problemas


def _es_numero(valor):
    return isinstance(valor, (int, float)) and not isinstance(valor, bool)


def revisar_hoja(plan, leido, fila0, col0):
    """Compare what Excel calculated (`leido`: rows from fila0, col0) with what each cell must give. Returns the problems."""
    problemas = []
    for spec in plan["filas"]:
        fila_rel = spec["fila"] - fila0
        for desplazamiento, esperado in enumerate(spec["esperado"]):
            col = spec["col"] + desplazamiento
            valor = leido[fila_rel][col - col0]
            celda = f"{get_column_letter(col)}{spec['fila']}"
            error = error_de_excel(valor)
            if error:
                problemas.append(f"{celda}: Excel devolvió {error}")
            elif _es_numero(esperado):
                if not _es_numero(valor) or not math.isclose(valor, esperado, rel_tol=TOLERANCIA_ANALISIS, abs_tol=1e-6):
                    problemas.append(f"{celda}: vale {valor!r}, debía valer {esperado!r}")
            elif valor != esperado:
                problemas.append(f"{celda}: dice {valor!r}, debía decir {esperado!r}")
    return problemas


def planear_colores_q(geom):
    """[(row1, col1, row2, col2, 'RRGGBB')]: each month column from its header cell to its Grand Total cell gets its
    calendar quarter's colour; neighbouring columns of one quarter merge into a single range."""
    rangos = []
    for clave, col in sorted(geom["meses"].items(), key=lambda par: par[1]):
        color = COLORES_Q[(parse_clave_mes(clave).month - 1) // 3 + 1]
        if rangos and rangos[-1][4] == color and rangos[-1][3] == col - 1:
            rangos[-1] = (*rangos[-1][:3], col, color)
        else:
            rangos.append((geom["fila_cabecera"], col, geom["fila_gt"], col, color))
    return rangos


def _pintar_trimestres(ws, geom):
    """Colour the month columns of one pivot by quarter."""
    for fila1, col1, fila2, col2, color in planear_colores_q(geom):
        ws.Range(ws.Cells(fila1, col1), ws.Cells(fila2, col2)).Interior.Color = _color_excel(color)


# --- Readability: dotted grid, centred values, black months ---
def _rango(ws, fila1, col1, fila2, col2):
    return ws.Range(ws.Cells(fila1, col1), ws.Cells(fila2, col2))


def _enmarcar(rango):
    """Dotted black line around every cell of `rango` (inner lines only exist with 2+ columns / rows)."""
    indices = list(XL_BORDES_EXTERNOS)
    if rango.Columns.Count > 1:
        indices.append(XL_INSIDE_VERTICAL)
    if rango.Rows.Count > 1:
        indices.append(XL_INSIDE_HORIZONTAL)
    for indice in indices:
        borde = rango.Borders(indice)
        borde.LineStyle = XL_DOT
        borde.Color = _color_excel(NEGRO)


def _centrar(rango):
    rango.HorizontalAlignment = XL_CENTER
    rango.VerticalAlignment = XL_CENTER


def _dar_formato_tabla(ws, geom, fila1, col1, fila2, col2):
    """One pivot (TableRange2 = fila1/col1..fila2/col2): dotted grid, centred values and black month columns (the
    pivot style writes white headers, unreadable on the quarter colours). Row labels in column A stay left-aligned."""
    _enmarcar(_rango(ws, fila1, col1, fila2, col2))
    _centrar(_rango(ws, geom["fila_cabecera"], col1 + 1, geom["fila_gt"], col2))
    meses = geom["meses"].values()
    _rango(ws, geom["fila_cabecera"], min(meses), geom["fila_gt"], max(meses)).Font.Color = _color_excel(NEGRO)


def _dar_formato_analisis(ws, plan):
    """Each analysis block (label row + its four rows): dotted grid, black text and centred month cells."""
    ultima_col = max(plan["columnas"])
    for primera, ultima in plan["grupos"]:
        bloque = _rango(ws, primera - 1, 1, ultima, ultima_col)
        _enmarcar(bloque)
        bloque.Font.Color = _color_excel(NEGRO)
        _centrar(_rango(ws, primera - 1, min(plan["columnas"]), ultima, ultima_col))


def _ajustar_anchos(ws, ultima_col):
    """Auto-fit, then give every value column some air; column A keeps its fixed width."""
    ws.UsedRange.Columns.AutoFit()
    ws.Columns(1).ColumnWidth = ANCHO_COLUMNA_A
    for col in range(2, ultima_col + 1):
        columna = ws.Columns(col)
        columna.ColumnWidth = max(columna.ColumnWidth + MARGEN_ANCHO, ANCHO_MINIMO_VALORES)


def _escribir_analisis(ws, plan):
    """Write the planned rows (one COM call per row of cells), group each block's four rows and leave the font uniform."""
    ultima_col = max(plan["columnas"])
    area = ws.Range(ws.Cells(plan["fila_inicio"], 1), ws.Cells(plan["fila_fin"], ultima_col))
    area.Font.Name = FUENTE
    area.Font.Size = TAM

    for spec in plan["filas"]:
        n = len(spec["formulas"])
        rango = ws.Range(ws.Cells(spec["fila"], spec["col"]), ws.Cells(spec["fila"], spec["col"] + n - 1))
        # .Formula is always en-US, whatever the Excel language.
        contenido = spec["formulas"][0] if n == 1 else (tuple(spec["formulas"]),)
        if spec["tipo"] == "formula":
            rango.Formula = contenido
        else:
            rango.Value = contenido
        if spec["formato"]:
            rango.NumberFormat = spec["formato"]
        if spec["negrita"]:
            rango.Font.Bold = True

    for primera, ultima in plan["grupos"]:
        ws.Range(ws.Cells(primera, 1), ws.Cells(ultima, 1)).EntireRow.Group()


def _agregar_analisis(ws, prev, cur, nombre_hoja, campo_fila):
    """Plan, write and VERIFY the analysis rows under the current-year pivot; raises RuntimeError if Excel's results
    differ from the pivots' numbers. Returns (summary dict, plan)."""
    fila_inicio = cur["fila_gt"] + 1 + FILAS_ANTES_ANALISIS
    plan = planear_analisis(prev, cur, fila_inicio)

    problemas = revisar_cuadre(plan, prev, cur)
    if problemas:
        raise RuntimeError(f"'{nombre_hoja}': el análisis no cuadra con las tablas dinámicas. " + "; ".join(problemas[:5]))

    _escribir_analisis(ws, plan)
    ws.Calculate()

    ultima_col = max(plan["columnas"])
    leido = _bloque(ws, fila_inicio, 1, plan["fila_fin"], ultima_col)
    problemas = revisar_hoja(plan, leido, fila_inicio, 1)
    if problemas:
        raise RuntimeError(
            f"'{nombre_hoja}': verificación de las filas de análisis fallida ({len(problemas)}): "
            + "; ".join(problemas[:5])
        )
    resumen = {"hoja": nombre_hoja, "campo": campo_fila, "elementos": plan["elementos"], "meses": plan["meses"],
               "fila_inicio": fila_inicio, "fila_fin": plan["fila_fin"]}
    return resumen, plan


def _construir_hoja(wb, cache, nombre_hoja, encabezado_hoja, campo_fila,
                    prefijo_tabla, anios, meses_por_anio, ocupados, update_status):
    """Build one comparison sheet: heading, one banner + one pivot per year (quarter colours, dotted grid) and, under
    the last pivot, the analysis rows. Returns (ws, [info de cada tabla], [advertencias], analisis | None)."""
    ws = _preparar_hoja(wb, nombre_hoja)
    _banner(ws, FILA_ENCABEZADO_HOJA, encabezado_hoja, AZUL_TITULO, tam=TAM + 1)

    geometrias = {}
    tablas, advertencias = [], []
    fila = FILA_PRIMERA_TABLA
    ancho_usado = 1   # right-most column holding a pivot

    for anio in anios:
        meses = meses_por_anio.get(anio, [])
        _banner(ws, fila - 1, TITULO_TABLA.format(anio=anio), GRIS_CREACIONES)

        if not meses:
            # No data for that year: write a note, not a pivot (a pivot cannot have every column hidden, and the
            # alternative would show the OTHER year's months under this banner).
            aviso = (f"Sin movimientos de {anio} en la pestaña '{HOJA_BASE}' "
                     f"— no hay nada que tabular.")
            ws.Cells(fila, 1).Value = aviso
            ws.Cells(fila, 1).Font.Italic = True
            advertencias.append(f"{nombre_hoja}: {aviso}")
            tablas.append({"hoja": nombre_hoja, "tabla": None, "anio": anio,
                           "meses": [], "total": None, "celda": None})
            fila += 1 + FILAS_ENTRE_TABLAS + 1
            continue

        update_status(
            f"   • {nombre_hoja} — {anio}: {len(meses)} mes(es) "
            f"({meses[0]} → {meses[-1]})"
        )

        nombre_tabla = _nombre_libre(f"{prefijo_tabla}_{anio}", ocupados)
        pt = _crear_tabla(cache, ws, fila, nombre_tabla, campo_fila, meses)

        rango = pt.TableRange2
        fila_fin = rango.Row + rango.Rows.Count - 1

        # Bottom-right cell = Grand Total of Grand Totals: a cheap control figure that must match the year's 'Importe'.
        try:
            total = rango.Cells(rango.Rows.Count, rango.Columns.Count).Value
            total = round(float(total), 2) if total is not None else None
        except Exception:
            total = None

        ultima_col = rango.Column + rango.Columns.Count - 1
        ancho_usado = max(ancho_usado, ultima_col)
        geometrias[anio] = leer_geometria(_bloque(ws, rango.Row, rango.Column, fila_fin, ultima_col),
                                          rango.Row, rango.Column)
        # Cosmetic only (two separate tries): a colour or border Excel refuses must not discard the pivots.
        try:
            _pintar_trimestres(ws, geometrias[anio])
        except Exception as e:
            advertencias.append(f"{nombre_hoja}: no pude pintar los trimestres de {anio}: {e}")
        try:
            _dar_formato_tabla(ws, geometrias[anio], rango.Row, rango.Column, fila_fin, ultima_col)
        except Exception as e:
            advertencias.append(f"{nombre_hoja}: no pude dar formato a la tabla de {anio}: {e}")

        tablas.append({
            "hoja":   nombre_hoja,
            "tabla":  nombre_tabla,
            "anio":   anio,
            "meses":  meses,
            "total":  total,
            "celda":  f"A{fila}",
        })

        fila = fila_fin + FILAS_ENTRE_TABLAS + 2   # +1 blank, +1 for the next banner

    analisis = None
    previa, actual = geometrias.get(anios[0]), geometrias.get(anios[-1])
    if previa and actual:
        update_status(f"   • {nombre_hoja}: filas de análisis (%, B/W, % VS YAGO, INDEX)")
        analisis, plan = _agregar_analisis(ws, previa, actual, nombre_hoja, campo_fila)
        try:
            _dar_formato_analisis(ws, plan)
        except Exception as e:
            advertencias.append(f"{nombre_hoja}: no pude dar formato a las filas de análisis: {e}")
    else:
        advertencias.append(
            f"{nombre_hoja}: falta la tabla de {anios[0]} o la de {anios[-1]}; "
            f"no se agregaron las filas de análisis."
        )

    # Widths last, once everything is on the sheet.
    try:
        _ajustar_anchos(ws, ancho_usado)
    except Exception:
        pass

    ws.Cells(1, 1).Select()   # leave the sheet scrolled to the top
    return ws, tablas, advertencias, analisis


# --- Main entry point ---
def construir_comparativos(
    ruta_libro,
    ruta_salida=None,
    mes=None,
    sobrescribir_original=True,
    callback_status=None,
):
    """Build the 'Comparativo BU Mes' and 'Comparativo Agrupador Mes' sheets in the Reservas workbook (normally the COPY
    construir_variaciones() just wrote). `mes` decides which year is 'current'. sobrescribir_original defaults to TRUE here,
    unlike the other modules: copying a copy would split the pivots and the matrices across two files.
    Returns a dict: ruta, anio_actual, anio_anterior, fila_encabezado, filas_base, hojas, tablas, meses_por_anio, advertencias,
    analisis (one summary per sheet that got the %, B/W, % VS YAGO, INDEX rows: hoja, campo, elementos, meses, filas)."""
    def update_status(mensaje):
        if callback_status:
            callback_status(mensaje)

    if not os.path.exists(ruta_libro):
        raise FileNotFoundError(f"Archivo no encontrado: {ruta_libro}")

    # --- Which two years are we comparing? ----------------------------
    if mes is None:
        fecha = datetime.today()
    elif isinstance(mes, str):
        fecha = parse_clave_mes(mes)
    else:
        fecha = mes
    anio_actual   = fecha.year
    anio_anterior = anio_actual - 1

    # --- Where the result goes ----------------------------------------
    if sobrescribir_original:
        ruta_final = os.path.abspath(ruta_libro)
    else:
        import shutil
        if not ruta_salida:
            ruta_salida = carpeta_output_desde_input(
                os.path.dirname(os.path.abspath(ruta_libro))
            )
        os.makedirs(ruta_salida, exist_ok=True)
        base, ext = os.path.splitext(os.path.basename(ruta_libro))
        ruta_final = os.path.abspath(
            os.path.join(ruta_salida, f"{base}_Comparativos{ext}")
        )
        shutil.copy2(ruta_libro, ruta_final)

    app = wb = pythoncom = None
    try:
        update_status("📂 Abriendo Excel para las tablas dinámicas...")
        app, pythoncom = abrir_excel()

        wb = app.Workbooks.Open(ruta_final, UpdateLinks=0, ReadOnly=False)
        ws_base = hoja_por_nombre(wb, HOJA_BASE)

        # --- Where does the source table start and end? ---------------
        fila_encabezado = _localizar_fila_encabezado(ws_base)
        encabezados     = _encabezados(ws_base, fila_encabezado)
        if not encabezados:
            raise ValueError(
                f"La fila {fila_encabezado} de la pestaña '{HOJA_BASE}' no tiene "
                f"encabezados. ¿Es el archivo correcto?"
            )

        c_mes = _indice_columna(encabezados, COL_MES)
        c_bu  = _indice_columna(encabezados, COL_BU)
        c_agr = _indice_columna(encabezados, COL_AGRUPADOR)
        _indice_columna(encabezados, COL_IMPORTE)   # fail early if it is missing

        fila_inicio = fila_encabezado + 1
        fila_fin    = _ultima_fila(ws_base, fila_inicio, (c_mes, c_bu, c_agr))
        if fila_fin is None:
            raise ValueError(
                f"No encontré datos en la pestaña '{HOJA_BASE}' a partir de la "
                f"fila {fila_inicio}.\n\n¿Es el archivo correcto?"
            )

        n_filas = fila_fin - fila_inicio + 1
        update_status(
            f"📊 Origen: '{HOJA_BASE}' filas {fila_encabezado}–{fila_fin} "
            f"({n_filas:,} renglones, {len(encabezados)} columnas)"
        )

        # --- Which months exist, and under which year? ----------------
        meses_por_anio = _meses_por_anio(ws_base, fila_inicio, fila_fin, c_mes)
        advertencias = []
        if None in meses_por_anio:
            raros = sorted(meses_por_anio.pop(None))[:8]
            advertencias.append(
                f"Valores de '{COL_MES}' con formato inesperado (se ignoran): "
                f"{', '.join(raros)}"
            )

        update_status(
            f"📅 Comparando {anio_anterior} (arriba) vs {anio_actual} (abajo) — "
            f"{len(meses_por_anio.get(anio_anterior, []))} y "
            f"{len(meses_por_anio.get(anio_actual, []))} mes(es) con datos"
        )

        # --- One cache, four pivots ---
        # All four tables read the same range, so they share one PivotCache: data stored once, one 'Actualizar' refreshes all.
        direccion = (
            f"'{ws_base.Name}'!R{fila_encabezado}C1:R{fila_fin}C{len(encabezados)}"
        )
        cache = wb.PivotCaches().Create(SourceType=XL_DATABASE, SourceData=direccion)

        ocupados = _nombres_de_tablas(wb)
        hojas, tablas, analisis = [], [], []
        anios = [anio_anterior, anio_actual]     # last year on top, current below

        for nombre_hoja, encabezado_hoja, campo_fila, prefijo in COMPARATIVOS:
            update_status(f"🧮 Construyendo '{nombre_hoja}'...")
            _ws, info, avisos, resumen_analisis = _construir_hoja(
                wb, cache, nombre_hoja, encabezado_hoja, campo_fila, prefijo,
                anios, meses_por_anio, ocupados, update_status,
            )
            hojas.append(nombre_hoja)
            tablas.extend(info)
            advertencias.extend(avisos)
            if resumen_analisis:
                analisis.append(resumen_analisis)

        update_status("💾 Guardando...")
        wb.Save()

        return {
            "ruta":            ruta_final,
            "anio_actual":     anio_actual,
            "anio_anterior":   anio_anterior,
            "fila_encabezado": fila_encabezado,
            "filas_base":      n_filas,
            "hojas":           hojas,
            "tablas":          tablas,
            "meses_por_anio":  {a: list(m) for a, m in sorted(meses_por_anio.items())},
            "advertencias":    advertencias,
            "analisis":        analisis,
        }

    finally:
        cerrar_excel(app, wb, pythoncom)


# --- Standalone run: python Comparativos.py ---
if __name__ == "__main__":
    print("=== Prueba de tablas dinámicas comparativas (standalone) ===")
    ruta = input("Ruta del archivo de Reservas (.xlsx): ").strip().strip('"')
    mes_txt = input("Mes de referencia [Enter = hoy, o p.ej. M07-26]: ").strip() or None

    try:
        resumen = construir_comparativos(ruta, mes=mes_txt, callback_status=print)
        print("\n🎉 LISTO 🎉")
        for clave, valor in resumen.items():
            print(f"  {clave:<18}: {valor}")
    except Exception as e:
        print(f"❌ Error construyendo los comparativos: {e}")
        raise
