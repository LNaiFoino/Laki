"""
Genera las 4 bases consolidadas de KPIs Guchi (TD/Jefatura x AMBA/INTERIOR)
a partir de "Bases para cuadro.xlsx".

Uso:
    python consolidar_kpis_guchi.py --input "Bases para cuadro.xlsx" --output "bases_consolidadas.xlsx"

Si no se pasan argumentos, usa las rutas de OneDrive documentadas en el pedido original.
"""

import argparse

import pandas as pd
from openpyxl import Workbook

DEFAULT_INPUT = (
    r"C:\Users\VME1494\OneDrive - MDLZ\Desktop\Proyectos Lau\Matriz TDs"
    r"\KPIs Guchi\Cuadro Guchi\Bases para cuadro.xlsx"
)
DEFAULT_OUTPUT = (
    r"C:\Users\VME1494\OneDrive - MDLZ\Desktop\Proyectos Lau\Matriz TDs"
    r"\KPIs Guchi\Cuadro Guchi\bases_consolidadas.xlsx"
)

STANDARD_COLS = [
    "Periodo", "TD_Direccion", "TD_Jefatura", "TD_Nombre", "PDV_ID", "PDV_Nombre",
    "Canal", "Categoria", "SKU_UNICOS", "CCC", "SO_TONS",
]

CANALES = ["Autoservicio", "Kiosco Ventana", "Maxi Kiosco", "Tradicionales", "Otros", "Reventa"]
CATEGORIAS = ["Beverages", "Biscuits", "Candies", "Chocolates", "Gums", "Dry Mixes"]

TD_AMBA = [
    "BACHAJO S.A", "CANDYSUR S.A.", "DELEZ S.R.L.", "GUDYS S.A.", "KRAFEI S.R.L.",
    "LAST MILE DISTRIBUCION S.A.", "LOGISEM S.A", "LYGA S.A.", "MKM DISTRIBUIDORA S.R.L.",
    "RUEDA QUE RUEDA S.R.L.", "SANJORT S.A.", "SCN DISTRIBUCION S.A.",
]
JEF_AMBA = ["GBA SUR", "GBA NORTE", "CAPITAL", "GBA OESTE"]
JEF_INTERIOR = [
    "COMAHUE", "CORDOBA", "CUYO", "LITORAL", "NEA", "NOA", "PATAGONIA",
    "PBA COSTA", "ROSARIO",
]

EMPTY_METRICS = {"CCCprom": 0, "SKUtot": 0, "CCC": 0, "SKUprom": 0, "SOtns": 0}


def normalize_name(value):
    if pd.isna(value):
        return value
    return str(value).strip().rstrip(".").strip()


def read_multiblock(path, sheet_name, n_blocks):
    """Lee una hoja con N bloques horizontales de 11 columnas (separados por 1
    columna vacía) y los apila verticalmente en un único DataFrame."""
    raw = pd.read_excel(path, sheet_name=sheet_name, header=None)
    blocks = []
    for b in range(n_blocks):
        start = b * 12
        data = raw.iloc[1:, start:start + 11].copy()
        data.columns = STANDARD_COLS
        data = data.dropna(subset=["Periodo"])
        blocks.append(data)
    df = pd.concat(blocks, ignore_index=True)

    df["TD_Nombre"] = df["TD_Nombre"].map(normalize_name)
    df["TD_Jefatura"] = df["TD_Jefatura"].map(
        lambda v: str(v).strip() if pd.notna(v) else v
    )
    df["Periodo"] = pd.to_numeric(df["Periodo"], errors="coerce").astype("Int64")
    df["PDV_ID"] = df["PDV_ID"].astype(str)
    for col in ("SKU_UNICOS", "CCC", "SO_TONS"):
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)
    return df


def load_cartera(path, sheet_name):
    df = pd.read_excel(path, sheet_name=sheet_name)
    df.columns = ["Anio", "Periodo", "TD_Direccion", "TD_Jefatura", "TD_Nombre", "CARTERA"]
    df["TD_Nombre"] = df["TD_Nombre"].map(normalize_name)
    df["TD_Jefatura"] = df["TD_Jefatura"].map(
        lambda v: str(v).strip() if pd.notna(v) else v
    )
    df["Periodo"] = pd.to_numeric(df["Periodo"], errors="coerce").astype("Int64")
    df["CARTERA"] = pd.to_numeric(df["CARTERA"], errors="coerce").fillna(0)
    return df


def load_dropdown_names_col_c(path, sheet_name):
    """Lee la columna C (TD_Nombre) de una hoja 'Lista desplegable ...',
    normaliza y deduplica preservando el orden de aparición."""
    df = pd.read_excel(path, sheet_name=sheet_name, header=0)
    col = df.iloc[:, 2]
    seen, result = set(), []
    for value in col.dropna():
        name = normalize_name(value)
        if name and name not in seen:
            seen.add(name)
            result.append(name)
    return result


def distinct_pdv_ccc(df, group_cols):
    """Suma, a través de todos los periodos, la cantidad de PDV_ID distintos
    por cada combinación de group_cols x Periodo."""
    if not group_cols:
        if df.empty:
            return 0
        return df.groupby("Periodo")["PDV_ID"].nunique().sum()
    per_period = (
        df.groupby(group_cols + ["Periodo"])["PDV_ID"].nunique().reset_index(name="CCC")
    )
    return per_period.groupby(group_cols)["CCC"].sum()


def _metric(cc, sku, so, n_months):
    cccprom = cc / n_months if n_months else 0
    skuprom = sku / cc if cc else 0
    return {"CCCprom": cccprom, "SKUtot": sku, "CCC": cc, "SKUprom": skuprom, "SOtns": so}


def build_metrics_table(df, entity_col, entities, n_months):
    """Calcula, para un dataframe ya acotado a un periodo (YTD=todos, Puntual=1
    mes) y a las entidades oficiales, todas las combinaciones
    (entidad, dim, valor) -> {CCCprom, SKUtot, CCC, SKUprom, SOtns}."""
    results = {}

    def add(entity, dim, dim_value, cc, sku, so):
        results[(entity, dim, dim_value)] = _metric(cc, sku, so, n_months)

    # --- Canal, por entidad real ---
    canal_ccc = distinct_pdv_ccc(df, [entity_col, "Canal"])
    canal_sums = df.groupby([entity_col, "Canal"]).agg(
        SKUtot=("SKU_UNICOS", "sum"), SOtns=("SO_TONS", "sum")
    )
    for entity in entities:
        for canal in CANALES:
            cc = canal_ccc.get((entity, canal), 0)
            if (entity, canal) in canal_sums.index:
                sku = canal_sums.loc[(entity, canal), "SKUtot"]
                so = canal_sums.loc[(entity, canal), "SOtns"]
            else:
                sku, so = 0, 0
            add(entity, "Canal", canal, cc, sku, so)

    # --- Canal|Total, por entidad real (PDV distintos sin filtrar canal) ---
    canal_tot_ccc = distinct_pdv_ccc(df, [entity_col])
    canal_tot_sums = df.groupby(entity_col).agg(
        SKUtot=("SKU_UNICOS", "sum"), SOtns=("SO_TONS", "sum")
    )
    for entity in entities:
        cc = canal_tot_ccc.get(entity, 0)
        if entity in canal_tot_sums.index:
            sku = canal_tot_sums.loc[entity, "SKUtot"]
            so = canal_tot_sums.loc[entity, "SOtns"]
        else:
            sku, so = 0, 0
        add(entity, "Canal", "Total", cc, sku, so)

    # --- Categoria, por entidad real ---
    cat_sums = df.groupby([entity_col, "Categoria"]).agg(
        CCC=("CCC", "sum"), SKUtot=("SKU_UNICOS", "sum"), SOtns=("SO_TONS", "sum")
    )
    for entity in entities:
        for cat in CATEGORIAS:
            if (entity, cat) in cat_sums.index:
                row = cat_sums.loc[(entity, cat)]
                cc, sku, so = row["CCC"], row["SKUtot"], row["SOtns"]
            else:
                cc, sku, so = 0, 0, 0
            add(entity, "Categoria", cat, cc, sku, so)

    # --- Categoria|Total == Canal|Total (misma formula, PDV distintos) ---
    for entity in entities:
        base = results[(entity, "Canal", "Total")]
        add(entity, "Categoria", "Total", base["CCC"], base["SKUtot"], base["SOtns"])

    # --- entidad "Total": agrega TODAS las entidades oficiales juntas ---
    canal_ccc_grand = distinct_pdv_ccc(df, ["Canal"])
    canal_sums_grand = df.groupby("Canal").agg(
        SKUtot=("SKU_UNICOS", "sum"), SOtns=("SO_TONS", "sum")
    )
    for canal in CANALES:
        cc = canal_ccc_grand.get(canal, 0) if not df.empty else 0
        if canal in canal_sums_grand.index:
            sku = canal_sums_grand.loc[canal, "SKUtot"]
            so = canal_sums_grand.loc[canal, "SOtns"]
        else:
            sku, so = 0, 0
        add("Total", "Canal", canal, cc, sku, so)

    canal_tot_ccc_grand = distinct_pdv_ccc(df, [])
    sku_grand = df["SKU_UNICOS"].sum()
    so_grand = df["SO_TONS"].sum()
    add("Total", "Canal", "Total", canal_tot_ccc_grand, sku_grand, so_grand)

    cat_sums_grand = df.groupby("Categoria").agg(
        CCC=("CCC", "sum"), SKUtot=("SKU_UNICOS", "sum"), SOtns=("SO_TONS", "sum")
    )
    for cat in CATEGORIAS:
        if cat in cat_sums_grand.index:
            row = cat_sums_grand.loc[cat]
            cc, sku, so = row["CCC"], row["SKUtot"], row["SOtns"]
        else:
            cc, sku, so = 0, 0, 0
        add("Total", "Categoria", cat, cc, sku, so)

    add("Total", "Categoria", "Total", canal_tot_ccc_grand, sku_grand, so_grand)

    return results


def build_year_metrics(df, entity_col, entities):
    """Devuelve (ytd_results, puntual_results) para un año/región dados."""
    df_off = df[df[entity_col].isin(entities)]
    periods = sorted(p for p in df_off["Periodo"].dropna().unique())
    n_months = len(periods)

    if n_months == 0:
        return {}, {}

    last_period = max(periods)
    ytd_results = build_metrics_table(df_off, entity_col, entities, n_months)

    df_last = df_off[df_off["Periodo"] == last_period]
    puntual_results = build_metrics_table(df_last, entity_col, entities, 1)

    return ytd_results, puntual_results


def assemble_sheet(entities, ytd_1, put_1, ytd_2, put_2):
    """Arma las 28 filas por entidad (YTD/Puntual x Canal/Categoria)."""
    scopes = [
        ("YTD", "Canal", CANALES + ["Total"]),
        ("YTD", "Categoria", CATEGORIAS + ["Total"]),
        ("Puntual", "Canal", CANALES + ["Total"]),
        ("Puntual", "Categoria", CATEGORIAS + ["Total"]),
    ]
    rows = []
    for entity in entities + ["Total"]:
        for scope, dim, values in scopes:
            src_1 = ytd_1 if scope == "YTD" else put_1
            src_2 = ytd_2 if scope == "YTD" else put_2
            for value in values:
                m1 = src_1.get((entity, dim, value), EMPTY_METRICS)
                m2 = src_2.get((entity, dim, value), EMPTY_METRICS)
                rows.append({
                    "Key": f"{entity}|{scope}_{dim}|{value}",
                    "CCCprom_1": m1["CCCprom"], "SKUtot_1": m1["SKUtot"],
                    "CCC_1": m1["CCC"], "SKUprom_1": m1["SKUprom"], "SOtns_1": m1["SOtns"],
                    "CCCprom_2": m2["CCCprom"], "SKUtot_2": m2["SKUtot"],
                    "CCC_2": m2["CCC"], "SKUprom_2": m2["SKUprom"], "SOtns_2": m2["SOtns"],
                })
    return pd.DataFrame(rows)


def cartera_section(cartera_df, entity_col, entities):
    """Para cada entidad, toma el valor de CARTERA en el último periodo
    disponible de cada año (2025 -> CarteraA, 2026 -> CarteraB)."""
    per_year = {}
    for year_prefix in ("2025", "2026"):
        sub_year = cartera_df[cartera_df["Periodo"].astype(str).str.startswith(year_prefix)]
        if sub_year.empty:
            per_year[year_prefix] = {}
            continue
        last_period = sub_year["Periodo"].max()
        sub_last = sub_year[sub_year["Periodo"] == last_period]
        sub_last = sub_last[sub_last[entity_col].isin(entities)]
        grouped = sub_last.groupby(entity_col)["CARTERA"].sum()
        per_year[year_prefix] = grouped.to_dict()

    rows = []
    for entity in entities:
        a = per_year["2025"].get(entity, 0)
        b = per_year["2026"].get(entity, 0)
        rows.append({"Key": entity, "CarteraA": a, "CarteraB": b})
    total_a = sum(per_year["2025"].get(e, 0) for e in entities)
    total_b = sum(per_year["2026"].get(e, 0) for e in entities)
    rows.append({"Key": "Total", "CarteraA": total_a, "CarteraB": total_b})
    return pd.DataFrame(rows)


def write_sheet(wb, sheet_name, main_df, cartera_df, entities):
    ws = wb.create_sheet(sheet_name)
    ws.append(list(main_df.columns))
    for row in main_df.itertuples(index=False):
        ws.append(list(row))

    ws.append([])
    ws.append(["Cartera"])
    ws.append(["Key", "CarteraA", "CarteraB"])
    for row in cartera_df.itertuples(index=False):
        ws.append(list(row))

    ws.append([])
    ws.append(["Opciones"])
    for entity in entities + ["Total"]:
        ws.append([entity])


def build_sheet_data(data_2025, data_2026, cartera_df, entity_col, entities):
    ytd_1, put_1 = build_year_metrics(data_2025, entity_col, entities)
    ytd_2, put_2 = build_year_metrics(data_2026, entity_col, entities)
    main_df = assemble_sheet(entities, ytd_1, put_1, ytd_2, put_2)
    cart_df = cartera_section(cartera_df, entity_col, entities)
    return main_df, cart_df


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", default=DEFAULT_INPUT, help="Ruta a 'Bases para cuadro.xlsx'")
    parser.add_argument("--output", default=DEFAULT_OUTPUT, help="Ruta de salida 'bases_consolidadas.xlsx'")
    args = parser.parse_args()

    print(f"Leyendo '{args.input}' ...")
    df_amba_2025 = read_multiblock(args.input, "2025 AMBA", 2)
    df_amba_2026 = read_multiblock(args.input, "2026 AMBA", 2)
    df_int_2025 = read_multiblock(args.input, "2025 INTERIOR", 3)
    df_int_2026 = read_multiblock(args.input, "2026 INTERIOR", 3)

    cartera_amba = load_cartera(args.input, "Cartera AMBA")
    cartera_int = load_cartera(args.input, "Cartera INTERIOR")

    td_interior = load_dropdown_names_col_c(args.input, "Lista desplegable INTERIOR")

    print("Calculando _Datos_tdAMBA ...")
    td_amba_main, td_amba_cart = build_sheet_data(
        df_amba_2025, df_amba_2026, cartera_amba, "TD_Nombre", TD_AMBA
    )

    print("Calculando _Datos_tdINT ...")
    td_int_main, td_int_cart = build_sheet_data(
        df_int_2025, df_int_2026, cartera_int, "TD_Nombre", td_interior
    )

    print("Calculando _Datos_jefAMBA ...")
    jef_amba_main, jef_amba_cart = build_sheet_data(
        df_amba_2025, df_amba_2026, cartera_amba, "TD_Jefatura", JEF_AMBA
    )

    print("Calculando _Datos_jefINT ...")
    jef_int_main, jef_int_cart = build_sheet_data(
        df_int_2025, df_int_2026, cartera_int, "TD_Jefatura", JEF_INTERIOR
    )

    wb = Workbook()
    wb.remove(wb.active)
    write_sheet(wb, "_Datos_tdAMBA", td_amba_main, td_amba_cart, TD_AMBA)
    write_sheet(wb, "_Datos_tdINT", td_int_main, td_int_cart, td_interior)
    write_sheet(wb, "_Datos_jefAMBA", jef_amba_main, jef_amba_cart, JEF_AMBA)
    write_sheet(wb, "_Datos_jefINT", jef_int_main, jef_int_cart, JEF_INTERIOR)

    print(f"Guardando '{args.output}' ...")
    wb.save(args.output)
    print("Listo.")


if __name__ == "__main__":
    main()
