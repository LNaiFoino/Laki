"""
Generador de Reporte Ejecutivo de KPIs Comerciales - Mondelez Argentina.

Lee "Bases para cuadro.xlsx" (bases consolidadas exportadas de Power BI) y genera
"Reporte Ejecutivo KPIs Comerciales.xlsx" con 4 hojas visibles (tablas interactivas
con desplegable, sin macros) respaldadas por 4 hojas ocultas de datos precalculados.

Uso:
    python kpis_comerciales_reporte.py [--input RUTA] [--output RUTA]
"""

from __future__ import annotations

import argparse
import sys
from dataclasses import dataclass, field
from pathlib import Path

import numpy as np
import pandas as pd
from python_calamine import CalamineWorkbook

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import IconSetRule
from openpyxl.worksheet.worksheet import Worksheet

# --------------------------------------------------------------------------- #
# CONFIGURACION
# --------------------------------------------------------------------------- #

DEFAULT_INPUT = (
    r"C:\Users\VME1494\OneDrive - MDLZ\Desktop\Proyectos Lau\Matriz TDs"
    r"\KPIs Guchi\Cuadro Guchi\Bases para cuadro.xlsx"
)
DEFAULT_OUTPUT = (
    r"C:\Users\VME1494\OneDrive - MDLZ\Desktop\Proyectos Lau\Matriz TDs"
    r"\KPIs Guchi\Cuadro Guchi\Reporte Ejecutivo KPIs Comerciales.xlsx"
)

YEAR1, YEAR2 = 2025, 2026

CANALES = ["Autoservicio", "Kiosco Ventana", "Maxi Kiosco", "Tradicionales", "Otros", "Reventa"]
CATEGORIAS = ["Beverages", "Biscuits", "Candies", "Chocolates", "Gums", "Dry Mixes"]

BASE_COLUMNS = [
    "Periodo", "TD_Direccion", "TD_Jefatura", "TD_Nombre", "PDV_ID", "PDV_Nombre",
    "Canal", "Categoria", "SKU_UNICOS", "CCC", "SO_TONS",
]
CCC_COLUMNS = [
    "Anio", "Periodo", "TD_Direccion", "TD_Jefatura", "TD_Nombre", "PDV_ID",
    "PDV_Nombre", "Canal", "CCC",
]
CARTERA_COLUMNS = ["Anio", "Periodo", "TD_Direccion", "TD_Jefatura", "TD_Nombre", "CARTERA"]

# Paleta corporativa
C_PRIMARY = "4F2683"
C_PRIMARY_DARK = "35005D"
C_SECONDARY = "D9C2F0"
C_LIGHT_BG = "F5EFFB"
C_TEXT = "262626"
C_GRID = "D9D2E0"

FONT_TITLE = Font(name="Calibri", size=18, bold=True, color=C_PRIMARY)
FONT_SUBTITLE = Font(name="Calibri", size=11, bold=False, color=C_PRIMARY)
FONT_FOOTER = Font(name="Calibri", size=9, bold=False, color=C_PRIMARY)
FONT_DROPDOWN = Font(name="Calibri", size=10, bold=True, color=C_PRIMARY_DARK)
FONT_HEADER1 = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
FONT_HEADER2 = Font(name="Calibri", size=10, bold=True, color=C_PRIMARY_DARK)
FONT_DATA = Font(name="Calibri", size=10, color=C_TEXT)
FONT_TOTAL = Font(name="Calibri", size=10, bold=True, color=C_PRIMARY_DARK)

FILL_HEADER1 = PatternFill("solid", fgColor=C_PRIMARY)
FILL_HEADER2 = PatternFill("solid", fgColor=C_SECONDARY)
FILL_DROPDOWN = PatternFill("solid", fgColor=C_SECONDARY)
FILL_BAND = PatternFill("solid", fgColor=C_LIGHT_BG)
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")
FILL_TOTAL = PatternFill("solid", fgColor=C_LIGHT_BG)

THIN_GRID = Side(style="thin", color=C_GRID)
BORDER_GRID = Border(left=THIN_GRID, right=THIN_GRID, top=THIN_GRID, bottom=THIN_GRID)
BORDER_DROPDOWN = Border(
    left=Side(style="thin", color=C_PRIMARY_DARK),
    right=Side(style="thin", color=C_PRIMARY_DARK),
    top=Side(style="thin", color=C_PRIMARY_DARK),
    bottom=Side(style="thin", color=C_PRIMARY_DARK),
)

NUMFMT_CCCPROM = "#,##0.0"
NUMFMT_SKUTOT = "#,##0"
NUMFMT_CCC = "#,##0"
NUMFMT_SKUPROM = "#,##0.0"
NUMFMT_SOTNS = "#,##0.00"
NUMFMT_VAR = "+0.0%;-0.0%;0.0%"
NUMFMT_CARTERA = "#,##0"

# Ancho de columnas (fila layout compartido por todas las hojas visibles)
COL_WIDTHS = {
    "A": 3, "B": 18, "C": 11, "D": 12, "E": 10, "F": 12, "G": 10, "H": 2,
    "I": 11, "J": 12, "K": 10, "L": 12, "M": 10, "N": 2, "O": 10, "P": 11,
    "Q": 11, "R": 10, "S": 2, "T": 2, "U": 12, "V": 12, "W": 10,
}

BLOCKS = ["YTD_Canal", "YTD_Categoria", "Puntual_Canal", "Puntual_Categoria"]

REPORTS = [
    dict(visible="Resumen Jefaturas AMBA", hidden="_Datos_jefAMBA", region="AMBA", filtro="jefatura"),
    dict(visible="Resumen Jefaturas Interior", hidden="_Datos_jefINT", region="INTERIOR", filtro="jefatura"),
    dict(visible="Resumen TDs AMBA", hidden="_Datos_tdAMBA", region="AMBA", filtro="td"),
    dict(visible="Resumen TDs Interior", hidden="_Datos_tdINT", region="INTERIOR", filtro="td"),
]


# --------------------------------------------------------------------------- #
# LECTURA DE HOJAS DE INPUT (con manejo de bloques horizontales repetidos)
# --------------------------------------------------------------------------- #

def _sheet_rows(wb: CalamineWorkbook, sheet_name: str) -> list:
    return wb.get_sheet_by_name(sheet_name).to_python(skip_empty_area=False)


def _split_horizontal_blocks(rows: list, marker: str, ncols: int, out_columns: list) -> pd.DataFrame:
    """Detecta bloques horizontales repetidos (misma tabla pegada hacia la derecha)
    buscando `marker` en la fila de headers, y los concatena verticalmente."""
    if not rows:
        return pd.DataFrame(columns=out_columns)

    header = rows[0]
    starts = [i for i, v in enumerate(header) if str(v).strip() == marker]
    if not starts:
        starts = [0]

    frames = []
    for start in starts:
        end = start + ncols
        block_rows = [row[start:end] for row in rows[1:]]
        block_rows = [r + [None] * (ncols - len(r)) for r in block_rows]
        df = pd.DataFrame(block_rows, columns=out_columns)
        df = df[df[out_columns[0]].notna() & (df[out_columns[0]].astype(str).str.strip() != "")]
        frames.append(df)

    if not frames:
        return pd.DataFrame(columns=out_columns)
    return pd.concat(frames, ignore_index=True)


def read_base_sheet(wb: CalamineWorkbook, sheet_name: str) -> pd.DataFrame:
    rows = _sheet_rows(wb, sheet_name)
    df = _split_horizontal_blocks(rows, marker="Periodo", ncols=len(BASE_COLUMNS), out_columns=BASE_COLUMNS)
    df["Periodo"] = pd.to_numeric(df["Periodo"], errors="coerce")
    df["SKU_UNICOS"] = pd.to_numeric(df["SKU_UNICOS"], errors="coerce").fillna(0)
    df["CCC"] = pd.to_numeric(df["CCC"], errors="coerce").fillna(0)
    df["SO_TONS"] = pd.to_numeric(df["SO_TONS"], errors="coerce").fillna(0)
    df = df.dropna(subset=["Periodo"])
    df["Periodo"] = df["Periodo"].astype(int)
    df["Anio"] = df["Periodo"] // 100
    return df


def read_ccc_sheet(wb: CalamineWorkbook, sheet_name: str) -> pd.DataFrame:
    rows = _sheet_rows(wb, sheet_name)
    df = _split_horizontal_blocks(rows, marker="Año", ncols=len(CCC_COLUMNS), out_columns=CCC_COLUMNS)
    df["Periodo"] = pd.to_numeric(df["Periodo"], errors="coerce")
    df["CCC"] = pd.to_numeric(df["CCC"], errors="coerce").fillna(0)
    df = df.dropna(subset=["Periodo"])
    df["Periodo"] = df["Periodo"].astype(int)
    df["Anio"] = pd.to_numeric(df["Anio"], errors="coerce").fillna(df["Periodo"] // 100).astype(int)
    return df


def read_cartera_sheet(wb: CalamineWorkbook, sheet_name: str) -> pd.DataFrame:
    rows = _sheet_rows(wb, sheet_name)
    if not rows:
        return pd.DataFrame(columns=CARTERA_COLUMNS)
    body = [r[: len(CARTERA_COLUMNS)] for r in rows[1:]]
    body = [r + [None] * (len(CARTERA_COLUMNS) - len(r)) for r in body]
    df = pd.DataFrame(body, columns=CARTERA_COLUMNS)
    df = df[df["Anio"].notna() & (df["Anio"].astype(str).str.strip() != "")]
    df["Periodo"] = pd.to_numeric(df["Periodo"], errors="coerce")
    df["CARTERA"] = pd.to_numeric(df["CARTERA"], errors="coerce").fillna(0)
    df = df.dropna(subset=["Periodo"])
    df["Periodo"] = df["Periodo"].astype(int)
    df["Anio"] = pd.to_numeric(df["Anio"], errors="coerce").astype(int)
    return df


def read_lista_desplegable(wb: CalamineWorkbook, sheet_name: str) -> tuple[list, list]:
    """Columnas C (Jefatura) y E (TD - Nombre) son independientes, con distinta
    longitud de datos. Se recorren completas, se excluye 'Total' y se deduplica
    manteniendo orden."""
    rows = _sheet_rows(wb, sheet_name)

    def _col(idx: int) -> list:
        values = []
        seen = set()
        for row in rows[1:]:
            if idx >= len(row):
                continue
            v = row[idx]
            if v is None:
                continue
            v = str(v).strip()
            if not v or v.lower() == "total":
                continue
            if v not in seen:
                seen.add(v)
                values.append(v)
        return values

    jefaturas = _col(2)
    tds = _col(4)
    return jefaturas, tds


# --------------------------------------------------------------------------- #
# CALCULO DE METRICAS
# --------------------------------------------------------------------------- #

@dataclass
class RegionData:
    base: pd.DataFrame
    ccc: pd.DataFrame
    cartera: pd.DataFrame
    jefaturas: list
    tds: list


def load_region(wb: CalamineWorkbook, suffix: str) -> RegionData:
    base1 = read_base_sheet(wb, f"{YEAR1} {suffix}")
    base2 = read_base_sheet(wb, f"{YEAR2} {suffix}")
    base = pd.concat([base1, base2], ignore_index=True)
    ccc = read_ccc_sheet(wb, f"CCC {suffix}")
    cartera = read_cartera_sheet(wb, f"Cartera {suffix}")
    jefaturas, tds = read_lista_desplegable(wb, f"Lista desplegable {suffix}")
    return RegionData(base=base, ccc=ccc, cartera=cartera, jefaturas=jefaturas, tds=tds)


def _n_periodos(ccc: pd.DataFrame, anio: int) -> int:
    periodos = ccc.loc[ccc["Anio"] == anio, "Periodo"].unique()
    return max(len(periodos), 1)


def _periodo_puntual(ccc: pd.DataFrame, anio: int) -> int | None:
    periodos = ccc.loc[ccc["Anio"] == anio, "Periodo"]
    if periodos.empty:
        return None
    return int(periodos.max())


def _filter_col(filtro: str) -> str:
    return "TD_Jefatura" if filtro == "jefatura" else "TD_Nombre"


def _metric_bundle(
    base_sub: pd.DataFrame, ccc_sub: pd.DataFrame, dimension: str, n_periodos: int, is_ytd: bool
) -> dict:
    """Calcula las 5 metricas para un subconjunto ya filtrado por filtro+periodo(s)+dimension."""
    sku_tot = float(base_sub["SKU_UNICOS"].sum())
    so_tns = float(base_sub["SO_TONS"].sum())

    if dimension == "Canal":
        ccc_sum = float(ccc_sub["CCC"].sum())
    else:
        ccc_sum = float(base_sub["CCC"].sum())

    ccc_prom = ccc_sum / n_periodos if is_ytd else ccc_sum
    sku_prom = sku_tot / ccc_sum if ccc_sum else 0.0

    return {
        "cccprom": ccc_prom,
        "skutot": sku_tot,
        "ccc": ccc_sum,
        "skuprom": sku_prom,
        "sotns": so_tns,
    }


def build_datos(region: RegionData, filtro: str) -> tuple[dict, dict]:
    """Devuelve (tabla_principal, tabla_cartera):
    - tabla_principal: {key -> {cccprom_1, skutot_1, ccc_1, skuprom_1, sotns_1,
                                 cccprom_2, skutot_2, ccc_2, skuprom_2, sotns_2}}
    - tabla_cartera: {filtro_valor -> (cartera_1, cartera_2)}
    """
    filtro_col = _filter_col(filtro)
    opciones = (region.jefaturas if filtro == "jefatura" else region.tds) + ["Total"]

    n_periodos = {YEAR1: _n_periodos(region.ccc, YEAR1), YEAR2: _n_periodos(region.ccc, YEAR2)}
    periodo_puntual = {YEAR1: _periodo_puntual(region.ccc, YEAR1), YEAR2: _periodo_puntual(region.ccc, YEAR2)}

    tabla_principal: dict[str, dict] = {}
    tabla_cartera: dict[str, tuple] = {}

    for opcion in opciones:
        if opcion == "Total":
            base_f = region.base
            ccc_f = region.ccc
            cartera_f = region.cartera
        else:
            base_f = region.base[region.base[filtro_col] == opcion]
            ccc_f = region.ccc[region.ccc[filtro_col] == opcion]
            cartera_f = region.cartera[region.cartera[filtro_col] == opcion]

        for block in BLOCKS:
            is_ytd = block.startswith("YTD")
            dimension = "Canal" if block.endswith("Canal") else "Categoria"
            dim_col = "Canal" if dimension == "Canal" else "Categoria"
            valores = CANALES if dimension == "Canal" else CATEGORIAS

            for anio in (YEAR1, YEAR2):
                if is_ytd:
                    base_anio = base_f[base_f["Anio"] == anio]
                    ccc_anio = ccc_f[ccc_f["Anio"] == anio]
                    divisor = n_periodos[anio]
                else:
                    p = periodo_puntual[anio]
                    base_anio = base_f[base_f["Periodo"] == p] if p is not None else base_f.iloc[0:0]
                    ccc_anio = ccc_f[ccc_f["Periodo"] == p] if p is not None else ccc_f.iloc[0:0]
                    divisor = 1

                sufijo = "1" if anio == YEAR1 else "2"

                for valor in valores:
                    key = f"{opcion}|{block}|{valor}"
                    base_dim = base_anio[base_anio[dim_col] == valor]
                    ccc_dim = ccc_anio[ccc_anio["Canal"] == valor] if dimension == "Canal" else ccc_anio
                    m = _metric_bundle(base_dim, ccc_dim, dimension, divisor, is_ytd)
                    d = tabla_principal.setdefault(key, {})
                    d[f"cccprom_{sufijo}"] = m["cccprom"]
                    d[f"skutot_{sufijo}"] = m["skutot"]
                    d[f"ccc_{sufijo}"] = m["ccc"]
                    d[f"skuprom_{sufijo}"] = m["skuprom"]
                    d[f"sotns_{sufijo}"] = m["sotns"]

                # Fila Total del bloque: recalculada con TODOS los datos agregados
                key_total = f"{opcion}|{block}|Total"
                m_total = _metric_bundle(base_anio, ccc_anio, dimension, divisor, is_ytd)
                d = tabla_principal.setdefault(key_total, {})
                d[f"cccprom_{sufijo}"] = m_total["cccprom"]
                d[f"skutot_{sufijo}"] = m_total["skutot"]
                d[f"ccc_{sufijo}"] = m_total["ccc"]
                d[f"skuprom_{sufijo}"] = m_total["skuprom"]
                d[f"sotns_{sufijo}"] = m_total["sotns"]

        # Cartera: solo periodo puntual, por año
        cart_vals = []
        for anio in (YEAR1, YEAR2):
            p = periodo_puntual[anio]
            if p is None:
                cart_vals.append(0.0)
                continue
            cart_vals.append(float(cartera_f.loc[cartera_f["Periodo"] == p, "CARTERA"].sum()))
        tabla_cartera[opcion] = tuple(cart_vals)

    return tabla_principal, tabla_cartera


# --------------------------------------------------------------------------- #
# ESCRITURA DEL WORKBOOK DE SALIDA
# --------------------------------------------------------------------------- #

def _set_cell(ws: Worksheet, row: int, col: int, value=None, font=None, fill=None, border=None,
              alignment=None, number_format=None):
    cell = ws.cell(row=row, column=col, value=value)
    if font is not None:
        cell.font = font
    if fill is not None:
        cell.fill = fill
    if border is not None:
        cell.border = border
    if alignment is not None:
        cell.alignment = alignment
    if number_format is not None:
        cell.number_format = number_format
    return cell


def write_hidden_sheet(wb: Workbook, sheet_name: str, tabla_principal: dict, tabla_cartera: dict, opciones: list) -> Worksheet:
    ws = wb.create_sheet(sheet_name)
    ws.sheet_state = "hidden"

    headers = ["Key", "CCCprom_1", "SKUtot_1", "CCC_1", "SKUprom_1", "SOtns_1",
               "CCCprom_2", "SKUtot_2", "CCC_2", "SKUprom_2", "SOtns_2"]
    for c, h in enumerate(headers, start=1):
        ws.cell(row=1, column=c, value=h)

    r = 2
    for key, d in tabla_principal.items():
        ws.cell(row=r, column=1, value=key)
        ws.cell(row=r, column=2, value=d.get("cccprom_1", 0.0))
        ws.cell(row=r, column=3, value=d.get("skutot_1", 0.0))
        ws.cell(row=r, column=4, value=d.get("ccc_1", 0.0))
        ws.cell(row=r, column=5, value=d.get("skuprom_1", 0.0))
        ws.cell(row=r, column=6, value=d.get("sotns_1", 0.0))
        ws.cell(row=r, column=7, value=d.get("cccprom_2", 0.0))
        ws.cell(row=r, column=8, value=d.get("skutot_2", 0.0))
        ws.cell(row=r, column=9, value=d.get("ccc_2", 0.0))
        ws.cell(row=r, column=10, value=d.get("skuprom_2", 0.0))
        ws.cell(row=r, column=11, value=d.get("sotns_2", 0.0))
        r += 1

    cartera_start = r + 2
    ws.cell(row=cartera_start - 1, column=1, value="Cartera")
    ws.cell(row=cartera_start, column=1, value="Key")
    ws.cell(row=cartera_start, column=2, value="CarteraA")
    ws.cell(row=cartera_start, column=3, value="CarteraB")
    rc = cartera_start + 1
    for opcion, (a, b) in tabla_cartera.items():
        ws.cell(row=rc, column=1, value=opcion)
        ws.cell(row=rc, column=2, value=a)
        ws.cell(row=rc, column=3, value=b)
        rc += 1

    lista_start = rc + 2
    ws.cell(row=lista_start - 1, column=1, value="Opciones")
    rl = lista_start
    for opcion in opciones:
        ws.cell(row=rl, column=1, value=opcion)
        rl += 1

    return ws, cartera_start, lista_start


def _block_index_match(hidden_sheet: str, hidden_col_letter: str, block_name: str, row: int) -> str:
    key_expr = f'$B$6&"|{block_name}|"&$B{row}'
    rng = f"{hidden_sheet}!$A:$A"
    idx_rng = f"{hidden_sheet}!${hidden_col_letter}:${hidden_col_letter}"
    return f'=IFERROR(INDEX({idx_rng},MATCH({key_expr},{rng},0)),0)'


def write_visible_sheet(
    wb: Workbook, visible_name: str, subtitle: str, hidden_name: str,
    opciones: list, opciones_range: str,
) -> int:
    ws = wb.create_sheet(visible_name)

    for letter, width in COL_WIDTHS.items():
        ws.column_dimensions[letter].width = width

    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 90
    ws.freeze_panes = "C10"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    _set_cell(ws, 2, 2, "Reporte Ejecutivo de KPIs", font=FONT_TITLE)
    _set_cell(ws, 3, 2, subtitle, font=FONT_SUBTITLE)
    _set_cell(ws, 4, 2, "Mondelez International", font=FONT_FOOTER)

    dd_cell = _set_cell(ws, 6, 2, opciones[0] if opciones else "Total",
                         font=FONT_DROPDOWN, fill=FILL_DROPDOWN, border=BORDER_DROPDOWN,
                         alignment=Alignment(horizontal="center", vertical="center"))
    dv = DataValidation(type="list", formula1=f"={opciones_range}", allow_blank=False)
    dv.error = "Seleccione un valor de la lista"
    dv.errorTitle = "Valor invalido"
    ws.add_data_validation(dv)
    dv.add(dd_cell)

    block_specs = [
        ("YTD_Canal", f"YTD {YEAR1}", f"YTD {YEAR2}", f"YTD {YEAR2} VS YTD {YEAR1}", CANALES, True),
        ("YTD_Categoria", f"YTD {YEAR1}", f"YTD {YEAR2}", f"YTD {YEAR2} VS YTD {YEAR1}", CATEGORIAS, False),
        ("Puntual_Canal", f"{YEAR1} Periodo", f"{YEAR2} Periodo", f"{YEAR2} VS {YEAR1}", CANALES, False),
        ("Puntual_Categoria", f"{YEAR1} Periodo", f"{YEAR2} Periodo", f"{YEAR2} VS {YEAR1}", CATEGORIAS, False),
    ]

    row = 8
    last_total_row = row
    for block_name, label1, label2, label3, valores, show_cartera in block_specs:
        _write_block(ws, row, block_name, label1, label2, label3, valores, hidden_name, show_cartera)
        last_total_row = row + 2 + len(valores)  # fila del Total de este bloque
        row += 2 + len(valores) + 1 + 1  # 2 headers + filas de datos + Total + separador

    return last_total_row


def _write_block(
    ws: Worksheet, start_row: int, block_name: str, label1: str, label2: str, label3: str,
    valores: list, hidden_name: str, show_cartera: bool,
) -> None:
    hdr1_row = start_row
    hdr2_row = start_row + 1
    data_start = start_row + 2
    total_row = data_start + len(valores)

    ws.merge_cells(start_row=hdr1_row, start_column=3, end_row=hdr1_row, end_column=7)
    ws.merge_cells(start_row=hdr1_row, start_column=9, end_row=hdr1_row, end_column=13)
    ws.merge_cells(start_row=hdr1_row, start_column=15, end_row=hdr1_row, end_column=18)
    _set_cell(ws, hdr1_row, 3, label1, font=FONT_HEADER1, fill=FILL_HEADER1,
              alignment=Alignment(horizontal="center"))
    _set_cell(ws, hdr1_row, 9, label2, font=FONT_HEADER1, fill=FILL_HEADER1,
              alignment=Alignment(horizontal="center"))
    _set_cell(ws, hdr1_row, 15, label3, font=FONT_HEADER1, fill=FILL_HEADER1,
              alignment=Alignment(horizontal="center"))
    if show_cartera:
        ws.merge_cells(start_row=hdr1_row, start_column=21, end_row=hdr1_row, end_column=23)
        _set_cell(ws, hdr1_row, 21, "Cartera", font=FONT_HEADER1, fill=FILL_HEADER1,
                  alignment=Alignment(horizontal="center"))

    metric_names = ["", "CCC prom", "SKU totales", "CCC", "SKU Promedio", "SO tns", "",
                     "CCC prom", "SKU totales", "CCC", "SKU Promedio", "SO tns", "",
                     "CCC var.", "SKU TOT var.", "SKU PROM var.", "SO tns var.", "", ""]
    ws.row_dimensions[hdr2_row].height = 28
    for i, name in enumerate(metric_names, start=2):
        _set_cell(ws, hdr2_row, i, name, font=FONT_HEADER2, fill=FILL_HEADER2,
                  alignment=Alignment(horizontal="center", vertical="center", wrap_text=True))
    if show_cartera:
        for col, name in ((21, f"Cartera {YEAR1}"), (22, f"Cartera {YEAR2}"), (23, "vs SPLY")):
            _set_cell(ws, hdr2_row, col, name, font=FONT_HEADER2, fill=FILL_HEADER2,
                      alignment=Alignment(horizontal="center", vertical="center", wrap_text=True))

    for i, valor in enumerate(valores):
        r = data_start + i
        _write_data_row(ws, r, valor, block_name, hidden_name, band=(i % 2 == 1), is_total=False)

    _write_data_row(ws, total_row, "Total", block_name, hidden_name, band=False, is_total=True)

    if show_cartera:
        _write_cartera_cells(ws, total_row, hidden_name, is_total_row=True, formatted=False)


def _write_data_row(ws: Worksheet, r: int, label: str, block_name: str, hidden_name: str, band: bool, is_total: bool) -> None:
    font = FONT_TOTAL if is_total else FONT_DATA
    fill = FILL_TOTAL if is_total else (FILL_BAND if band else FILL_WHITE)

    _set_cell(ws, r, 2, label, font=font, fill=fill, border=BORDER_GRID)

    col_to_hidden = {3: "B", 4: "C", 5: "D", 7: "F", 9: "G", 10: "H", 11: "I", 13: "K"}
    for col, hidden_letter in col_to_hidden.items():
        formula = _block_index_match(hidden_name, hidden_letter, block_name, r)
        numfmt = NUMFMT_CCCPROM if col in (3, 9) else NUMFMT_SKUTOT if col in (4, 10) else \
            NUMFMT_CCC if col in (5, 11) else NUMFMT_SOTNS
        _set_cell(ws, r, col, formula, font=font, fill=fill, border=BORDER_GRID, number_format=numfmt)

    _set_cell(ws, r, 6, f"=IFERROR(D{r}/E{r},0)", font=font, fill=fill, border=BORDER_GRID, number_format=NUMFMT_SKUPROM)
    _set_cell(ws, r, 12, f"=IFERROR(J{r}/K{r},0)", font=font, fill=fill, border=BORDER_GRID, number_format=NUMFMT_SKUPROM)

    _set_cell(ws, r, 15, f"=IFERROR(I{r}/C{r}-1,0)", font=font, fill=fill, border=BORDER_GRID, number_format=NUMFMT_VAR)
    _set_cell(ws, r, 16, f"=IFERROR(J{r}/D{r}-1,0)", font=font, fill=fill, border=BORDER_GRID, number_format=NUMFMT_VAR)
    _set_cell(ws, r, 17, f"=IFERROR(L{r}/F{r}-1,0)", font=font, fill=fill, border=BORDER_GRID, number_format=NUMFMT_VAR)
    _set_cell(ws, r, 18, f"=IFERROR(M{r}/G{r}-1,0)", font=font, fill=fill, border=BORDER_GRID, number_format=NUMFMT_VAR)

    # Columnas separadoras H(8), N(14), S(19), T(20): sin ningun formato
    ws.cell(row=r, column=8, value=None)
    ws.cell(row=r, column=14, value=None)
    ws.cell(row=r, column=19, value=None)
    ws.cell(row=r, column=20, value=None)


def _write_cartera_cells(ws: Worksheet, r: int, hidden_name: str, is_total_row: bool, formatted: bool) -> None:
    key_expr = "$B$6"
    rng = f"{hidden_name}!$A:$A"
    formula_u = f'=IFERROR(INDEX({hidden_name}!$B:$B,MATCH({key_expr},{rng},0)),0)'
    formula_v = f'=IFERROR(INDEX({hidden_name}!$C:$C,MATCH({key_expr},{rng},0)),0)'
    # Fila total en columnas U:W queda sin el formato "Total" (segun spec), solo numero.
    _set_cell(ws, r, 21, formula_u, font=FONT_DATA, number_format=NUMFMT_CARTERA)
    _set_cell(ws, r, 22, formula_v, font=FONT_DATA, number_format=NUMFMT_CARTERA)
    _set_cell(ws, r, 23, f"=IFERROR(V{r}/U{r}-1,0)", font=FONT_DATA, number_format=NUMFMT_VAR)


def add_conditional_formatting(ws: Worksheet, last_row: int) -> None:
    """IconSet 3Arrows en O:R. Umbrales: <-0.01 flecha roja, entre -0.01 y 0
    flecha amarilla, >=0 flecha verde."""
    rng = f"O10:R{last_row}"
    rule = IconSetRule(icon_style="3Arrows", type="num", values=[0, -0.01, 0], showValue=True)
    ws.conditional_formatting.add(rng, rule)


def order_sheets(wb: Workbook) -> None:
    visibles = [s for s in wb.sheetnames if not s.startswith("_")]
    ocultas = [s for s in wb.sheetnames if s.startswith("_")]
    wb._sheets = [wb[name] for name in visibles + ocultas]


# --------------------------------------------------------------------------- #
# ORQUESTACION
# --------------------------------------------------------------------------- #

def generar_reporte(input_path: str, output_path: str) -> None:
    print(f"Leyendo {input_path} ...")
    wb_in = CalamineWorkbook.from_path(input_path)

    print("Procesando AMBA ...")
    amba = load_region(wb_in, "AMBA")
    print("Procesando INTERIOR ...")
    interior = load_region(wb_in, "INTERIOR")

    regiones = {"AMBA": amba, "INTERIOR": interior}

    wb_out = Workbook()
    wb_out.remove(wb_out.active)

    for spec in REPORTS:
        region = regiones[spec["region"]]
        filtro = spec["filtro"]
        print(f"Calculando {spec['visible']} ...")
        tabla_principal, tabla_cartera = build_datos(region, filtro)
        opciones = (region.jefaturas if filtro == "jefatura" else region.tds) + ["Total"]

        _, cartera_start, lista_start = write_hidden_sheet(
            wb_out, spec["hidden"], tabla_principal, tabla_cartera, opciones
        )
        opciones_range = f"{spec['hidden']}!$A${lista_start}:$A${lista_start + len(opciones) - 1}"

        last_row = write_visible_sheet(
            wb_out, spec["visible"], spec["visible"], spec["hidden"], opciones, opciones_range
        )
        add_conditional_formatting(wb_out[spec["visible"]], last_row=last_row)

    order_sheets(wb_out)

    print(f"Guardando {output_path} ...")
    try:
        wb_out.save(output_path)
    except PermissionError as exc:
        raise SystemExit(
            f"No se pudo guardar el archivo. Verifique que '{output_path}' "
            "este cerrado en Excel e intente nuevamente."
        ) from exc

    print("Listo.")


def main() -> None:
    parser = argparse.ArgumentParser(description="Genera el Reporte Ejecutivo de KPIs Comerciales")
    parser.add_argument("--input", default=DEFAULT_INPUT, help="Ruta del Excel de bases (input)")
    parser.add_argument("--output", default=DEFAULT_OUTPUT, help="Ruta del Excel ejecutivo (output)")
    args = parser.parse_args()

    if not Path(args.input).exists():
        sys.exit(f"No se encontro el archivo de input: {args.input}")

    generar_reporte(args.input, args.output)


if __name__ == "__main__":
    main()
