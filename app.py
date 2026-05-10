import streamlit as st
import pandas as pd
import io
import os
import re
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# ─────────────────────────────────────────────
# PAGE CONFIG
# ─────────────────────────────────────────────
st.set_page_config(
    page_title="Automatización Contabilidad — Jugando y Educando",
    page_icon="📊",
    layout="wide",
)

# ─────────────────────────────────────────────
# CONSTANTS
# ─────────────────────────────────────────────

# Adquiriencias
ACCOUNT_CODES = {
    "Caja":                  1105,
    "Reteiva":               135517,
    "Reteica":               135518,
    "Retefuente":            135515,
    "Comisiones bancarias":  5305,
    "Banco de Bogotá":       111050,
}
RETEIVA_RATE    = 15
RETEICA_RATE    = 4.14
RETEFUENTE_RATE = 1.5

# Ventas DIAN → Siigo
SIIGO_FIXED = {
    "Tipo de comprobante":     1,
    "Identificación vendedor": 1061695865,
    "Cantidad producto":       1,
    "Código forma de pago":    1,
}

PREFIJO_TO_CENTRO = {
    "FJE": "10600-1",
    "FEA": "1000045-1",
    "OVD": "1051553-1",
    "FEB": "1001052-1",
    "FEV": "1051013-1",
    "FEQ": "1050011-1",
}
SIIGO_COLS = [
    "Tipo de comprobante", "Consecutivo", "Identificación tercero",
    "Sucursal", "Código centro/subcentro de costos", "Fecha de elaboración",
    "Sigla Moneda", "Tasa de cambio", "Nombre contacto", "Email Contacto",
    "Orden de compra", "Orden de entrega", "Fecha orden de entrega",
    "Código producto", "Descripción producto", "Identificación vendedor",
    "Código de Bodega", "Cantidad producto", "Valor unitario",
    "Valor Descuento", "Base AIU", "Identificación ingreso para terceros",
    "Código impuesto cargo", "Código impuesto cargo dos",
    "Código impuesto retención", "Código ReteICA", "Código ReteIVA",
    "Código forma de pago", "Valor Forma de Pago", "Fecha Vencimiento",
    "Observaciones",
]

# Styles
BLUE_DARK  = "1F4E79"
BLUE_LIGHT = "BDD7EE"
WHITE      = "FFFFFF"

# ─────────────────────────────────────────────
# SHARED UTILITIES
# ─────────────────────────────────────────────

def normalize_col(name: str) -> str:
    return re.sub(r"\s+", " ", str(name).strip().replace("\xa0", " "))

def parse_currency(val) -> float:
    if isinstance(val, (int, float)):
        return float(val)
    if isinstance(val, str):
        try:
            return float(val.replace("$", "").replace(",", "").strip())
        except ValueError:
            return 0.0
    return 0.0

def find_col(cols, *keywords):
    for kw in keywords:
        for col in cols:
            if kw.lower() in col.lower():
                return col
    return None

def _header_style(cell, bg=BLUE_DARK, fg=WHITE):
    cell.font      = Font(name="Arial", size=10, bold=True, color=fg)
    cell.fill      = PatternFill("solid", start_color=bg, end_color=bg)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

def _body_style(cell, bold=False):
    cell.font = Font(name="Arial", size=10, bold=bold)

def _money(cell, bold=False):
    _body_style(cell, bold=bold)
    cell.number_format = "#,##0.00"
    cell.alignment = Alignment(horizontal="right")

def render_logos(base_dir):
    logo_juga  = os.path.join(base_dir, "logo_transparente.png")
    logo_banco = os.path.join(base_dir, "Banco_de_Bogotá_logo.svg.png")
    col1, col2 = st.columns([3, 1])
    with col1:
        if os.path.exists(logo_juga):
            st.image(logo_juga, width=320)
    with col2:
        if os.path.exists(logo_banco):
            st.image(logo_banco, width=220)

# ─────────────────────────────────────────────
# MODULE 1: ADQUIRIENCIAS BANCO DE BOGOTÁ
# ─────────────────────────────────────────────

def find_valor_iva(cols):
    for col in cols:
        low = col.lower()
        if "iva" in low and "valor" in low and "comis" not in low:
            return col
    return None

def adq_load_csv(file):
    try:
        file.seek(0)
        df = pd.read_csv(file, encoding="latin-1", dtype=str)
        df.columns = [normalize_col(c) for c in df.columns]
        return df
    except Exception as e:
        st.error(f"Error leyendo el archivo: {e}")
        return None

def adq_process(df_raw):
    cols = df_raw.columns.tolist()
    c_codigo     = find_col(cols, "Establecimiento")
    c_iva        = find_valor_iva(cols)
    c_propina    = find_col(cols, "Propina")
    c_total      = find_col(cols, "Valor Total")
    c_descuento  = find_col(cols, "Descuento")
    c_iva_com    = find_col(cols, "Iva Com", "Comisi")
    c_retefuente = find_col(cols, "Retefuente")
    c_reteiva    = find_col(cols, "ReteIva", "ReteIVA")
    c_neto       = find_col(cols, "Neto Abonado")
    c_reteica    = find_col(cols, "ReteICA", "ReteIca")
    c_venta      = find_col(cols, "Valor Venta")

    pivot_money_cols = [c for c in [c_iva, c_propina, c_total, c_descuento, c_iva_com,
                                     c_retefuente, c_reteiva, c_neto, c_reteica, c_venta] if c]
    PIVOT_LABELS = {
        c_iva: "Valor IVA", c_propina: "Valor Propina", c_total: "Valor Total",
        c_descuento: "Valor Descuento", c_iva_com: "Iva Comisión",
        c_retefuente: "Valor Retefuente", c_reteiva: "Valor ReteIva",
        c_neto: "Valor Neto Abonado", c_reteica: "Valor ReteICA", c_venta: "Valor Venta",
    }

    df = df_raw.copy()
    for col in pivot_money_cols:
        df[col] = df[col].apply(parse_currency)
    df[c_codigo] = df[c_codigo].str.strip()

    pivot = (df.groupby(c_codigo)[pivot_money_cols].sum().reset_index()
               .rename(columns={c_codigo: "Código Establecimiento", **PIVOT_LABELS})
               .sort_values("Código Establecimiento").reset_index(drop=True))

    T    = pivot.sum(numeric_only=True)
    vt   = T.get("Valor Total", 0)
    ri   = T.get("Valor ReteIva", 0)
    rc   = T.get("Valor ReteICA", 0)
    rf   = T.get("Valor Retefuente", 0)
    desc = T.get("Valor Descuento", 0)
    banco = vt - ri - rc - rf - desc

    rows = [
        ("Caja",                 ACCOUNT_CODES["Caja"],                 None,  vt,   None),
        ("Reteiva",              ACCOUNT_CODES["Reteiva"],              ri,    None, ri   * 100  / RETEIVA_RATE),
        ("Reteica",              ACCOUNT_CODES["Reteica"],              rc,    None, rc   * 1000 / RETEICA_RATE),
        ("Retefuente",           ACCOUNT_CODES["Retefuente"],           rf,    None, rf   * 100  / RETEFUENTE_RATE),
        ("Comisiones bancarias", ACCOUNT_CODES["Comisiones bancarias"], desc,  None, None),
        ("Banco de Bogotá",      ACCOUNT_CODES["Banco de Bogotá"],      banco, None, None),
        ("Total",                None,                                  vt,    vt,   None),
    ]
    accounting = pd.DataFrame(rows, columns=["Cuenta", "Código", "Débito", "Crédito", "Ajuste Discriminación"])
    return df, pivot, accounting

def adq_generate_excel(df_raw, pivot, accounting):
    wb = Workbook()
    total_fill = PatternFill("solid", start_color=BLUE_LIGHT, end_color=BLUE_LIGHT)

    # Sheet 1 – data_cruda
    ws1 = wb.active
    ws1.title = "data_cruda"
    ws1.freeze_panes = "A2"
    headers = df_raw.columns.tolist()
    for ci, h in enumerate(headers, 1):
        _header_style(ws1.cell(row=1, column=ci, value=h))
        ws1.column_dimensions[get_column_letter(ci)].width = max(len(h) + 2, 14)
    for ri, row in enumerate(df_raw.itertuples(index=False), 2):
        for ci, val in enumerate(row, 1):
            _body_style(ws1.cell(row=ri, column=ci, value=val))

    # Sheet 2 – tabla_dinamica
    ws2 = wb.create_sheet("tabla_dinamica")
    ws2.freeze_panes = "B2"
    p_cols = pivot.columns.tolist()
    for ci, h in enumerate(p_cols, 1):
        _header_style(ws2.cell(row=1, column=ci, value=h))
    for ri, row in enumerate(pivot.itertuples(index=False), 2):
        for ci, val in enumerate(row, 1):
            cell = ws2.cell(row=ri, column=ci, value=val)
            if ci == 1:
                _body_style(cell)
            else:
                _money(cell)
    total_row = len(pivot) + 2
    tc = ws2.cell(row=total_row, column=1, value="Total general")
    _body_style(tc, bold=True)
    tc.fill = total_fill
    for ci in range(2, len(p_cols) + 1):
        col_letter = get_column_letter(ci)
        cell = ws2.cell(row=total_row, column=ci)
        cell.value = f"=SUM({col_letter}2:{col_letter}{total_row - 1})"
        _money(cell, bold=True)
        cell.fill = total_fill
    ws2.column_dimensions["A"].width = 26
    for ci in range(2, len(p_cols) + 1):
        ws2.column_dimensions[get_column_letter(ci)].width = 22

    # Sheet 3 – sigo_output
    ws3 = wb.create_sheet("sigo_output")
    for ci, h in enumerate(["Cuenta", "Código", "Débito", "Crédito", "Ajuste Discriminación"], 1):
        _header_style(ws3.cell(row=1, column=ci, value=h))
    for ri, row in enumerate(accounting.itertuples(index=False), 2):
        is_total = row[0] == "Total"
        for ci in range(1, 6):
            val = row[ci - 1]
            cell = ws3.cell(row=ri, column=ci, value=val)
            if is_total:
                cell.fill = total_fill
            if ci in [3, 4, 5] and val is not None:
                _money(cell, bold=is_total)
            else:
                _body_style(cell, bold=is_total)
    ws3.column_dimensions["A"].width = 26
    ws3.column_dimensions["B"].width = 14
    ws3.column_dimensions["C"].width = 20
    ws3.column_dimensions["D"].width = 20
    ws3.column_dimensions["E"].width = 28

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()

def render_adquiriencias(base_dir):
    render_logos(base_dir)
    st.title("Adquiriencias Banco de Bogotá")
    st.caption("Sube el CSV del banco → tabla contable lista para Sigo y Excel de soporte.")
    st.divider()

    uploaded = st.file_uploader("Cargar archivo CSV del banco", type=["csv"], label_visibility="collapsed")
    if not uploaded:
        return

    df_raw = adq_load_csv(uploaded)
    if df_raw is None:
        return

    df, pivot, accounting = adq_process(df_raw)

    total_transacciones = len(df)
    valor_total         = accounting.loc[accounting["Cuenta"] == "Caja", "Crédito"].values[0]
    neto_banco          = accounting.loc[accounting["Cuenta"] == "Banco de Bogotá", "Débito"].values[0]

    c1, c2, c3 = st.columns(3)
    c1.metric("Transacciones",       f"{total_transacciones:,}")
    c2.metric("Valor Total Ventas",  f"${valor_total:,.0f}")
    c3.metric("Neto Abonado Banco",  f"${neto_banco:,.0f}")
    st.divider()

    deb = accounting.loc[accounting["Cuenta"] == "Total", "Débito"].values[0]
    cre = accounting.loc[accounting["Cuenta"] == "Total", "Crédito"].values[0]
    if abs(deb - cre) < 1:
        st.success(f"✅ Cuadre contable correcto — Total: ${deb:,.0f}")
    else:
        st.error(f"❌ Descuadre — Débito: ${deb:,.0f} | Crédito: ${cre:,.0f}")

    st.subheader("Tabla Contable Sigo")

    def fmt(val):
        if val is None or (isinstance(val, float) and pd.isna(val)):
            return ""
        return f"${val:,.0f}"

    disp = accounting.copy()
    disp["Código"]                = disp["Código"].apply(lambda x: str(int(x)) if pd.notna(x) and x is not None else "")
    disp["Débito"]                = disp["Débito"].apply(fmt)
    disp["Crédito"]               = disp["Crédito"].apply(fmt)
    disp["Ajuste Discriminación"] = disp["Ajuste Discriminación"].apply(fmt)

    def highlight_total(row):
        if row["Cuenta"] == "Total":
            return ["background-color: #BDD7EE; font-weight: bold"] * len(row)
        return [""] * len(row)

    st.dataframe(disp.style.apply(highlight_total, axis=1), use_container_width=True, hide_index=True)

    with st.expander("Ver tabla dinámica por establecimiento"):
        disp_pivot = pivot.copy()
        for col in [c for c in pivot.columns if c != "Código Establecimiento"]:
            disp_pivot[col] = disp_pivot[col].apply(lambda x: f"${x:,.0f}")
        st.dataframe(disp_pivot, use_container_width=True, hide_index=True)

    st.divider()
    excel_bytes = adq_generate_excel(df_raw, pivot, accounting)
    st.download_button(
        label="⬇️ Descargar Excel",
        data=excel_bytes,
        file_name=uploaded.name.replace(".csv", "_sigo.xlsx"),
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
        type="primary",
    )


# ─────────────────────────────────────────────
# MODULE 2: REGISTRO DE VENTAS DIAN → SIIGO
# ─────────────────────────────────────────────

def ventas_load(file):
    fname = file.name.lower()
    try:
        if fname.endswith(".ods"):
            df = pd.read_excel(file, engine="odf", dtype=str, sheet_name=0)
        elif fname.endswith((".xlsx", ".xls")):
            df = pd.read_excel(file, dtype=str, sheet_name=0)
        elif fname.endswith(".csv"):
            file.seek(0)
            df = pd.read_csv(file, dtype=str)
        else:
            st.error("Formato no soportado. Usa .ods, .xlsx o .csv.")
            return None
        df.columns = [normalize_col(c) for c in df.columns]
        return df
    except Exception as e:
        st.error(f"Error leyendo el archivo: {e}")
        return None

def _build_siigo_row(folio, prefijo, fecha, nit, iva, total, tipo):
    """Build one Siigo row. tipo: 'gravada' | 'exenta'"""
    valor_unitario = round(total - iva, 2)
    centro = PREFIJO_TO_CENTRO.get(
        str(prefijo).strip().upper() if prefijo else "",
        str(prefijo) if prefijo else "",
    )
    cod_producto = 1 if tipo == "gravada" else 3
    cod_impuesto = 1 if tipo == "gravada" else "0 - revisar en Siigo el codigo de impuesto exento"

    row = {col: None for col in SIIGO_COLS}
    row["Tipo de comprobante"]               = SIIGO_FIXED["Tipo de comprobante"]
    row["Consecutivo"]                       = folio
    row["Identificación tercero"]            = nit
    row["Código centro/subcentro de costos"] = centro
    row["Fecha de elaboración"]              = fecha
    row["Código producto"]                   = cod_producto
    row["Identificación vendedor"]           = SIIGO_FIXED["Identificación vendedor"]
    row["Cantidad producto"]                 = SIIGO_FIXED["Cantidad producto"]
    row["Valor unitario"]                    = valor_unitario
    row["Código impuesto cargo"]             = cod_impuesto
    row["Código forma de pago"]              = SIIGO_FIXED["Código forma de pago"]
    row["Valor Forma de Pago"]               = total
    return row

def ventas_process(df_dian):
    cols = df_dian.columns.tolist()
    c_folio   = find_col(cols, "Folio")
    c_prefijo = find_col(cols, "Prefijo")
    c_fecha   = find_col(cols, "Fecha Emisión", "Fecha Emision")
    c_nit     = find_col(cols, "NIT Receptor")
    c_iva     = find_col(cols, "IVA")
    c_total   = find_col(cols, "Total")
    c_estado  = find_col(cols, "Estado")

    df = df_dian.copy()

    # Filter: only approved
    if c_estado:
        df = df[df[c_estado].str.contains("Aprobado", case=False, na=False)].reset_index(drop=True)

    # Filter: omit DNE
    if c_prefijo:
        df = df[df[c_prefijo].str.strip().str.upper() != "DNE"].reset_index(drop=True)

    # Parse numeric
    for col in [c_iva, c_total]:
        if col:
            df[col] = df[col].apply(parse_currency)

    # Classify: gravada / exenta / mixta
    # CC1 = base gravable implícita = IVA × 100/19
    # CC2 = IVA + CC1 − Total  →  0 si 100% gravada, −base_exenta si hay exentos
    df["_cc1"] = df[c_iva] * 100.0 / 19.0
    df["_cc2"] = df[c_iva] + df["_cc1"] - df[c_total]

    def _classify(row):
        if abs(row["_cc2"]) < 1.0:   # diferencia < $1 = error de redondeo → gravada pura
            return "gravada"
        if abs(row[c_iva]) < 0.01:   # sin IVA → exenta pura
            return "exenta"
        return "mixta"                # IVA > 0 y CC2 significativo → productos mixtos

    df["_tipo"] = df.apply(_classify, axis=1)

    raw_cols       = [c for c in df.columns if not c.startswith("_")]
    df_gravadas    = df[df["_tipo"] == "gravada"][raw_cols].copy()
    df_exentas     = df[df["_tipo"] == "exenta"][raw_cols].copy()
    df_mixtas      = df[df["_tipo"] == "mixta"][raw_cols].copy()
    df_mixtas_full = df[df["_tipo"] == "mixta"].copy()  # incluye columnas internas

    siigo_gravable = []
    siigo_exentas  = []

    def _vals(row):
        return (
            str(row[c_folio])   if c_folio   else "",
            row[c_prefijo]      if c_prefijo else "",
            row[c_fecha]        if c_fecha   else "",
            row[c_nit]          if c_nit     else "",
            float(row[c_iva])   if c_iva     else 0.0,
            float(row[c_total]) if c_total   else 0.0,
        )

    # Gravadas puras → Siigo
    for _, row in df_gravadas.iterrows():
        folio, prefijo, fecha, nit, iva, total = _vals(row)
        siigo_gravable.append(_build_siigo_row(folio, prefijo, fecha, nit, iva, total, "gravada"))

    # Exentas puras → Siigo
    for _, row in df_exentas.iterrows():
        folio, prefijo, fecha, nit, iva, total = _vals(row)
        siigo_exentas.append(_build_siigo_row(folio, prefijo, fecha, nit, iva, total, "exenta"))

    # Mixtas → split en dos filas Siigo + filas de lógica
    logica_rows = []
    for _, row in df_mixtas_full.iterrows():
        folio, prefijo, fecha, nit, iva, total_orig = _vals(row)
        total_grav = round(row["_cc1"], 2)          # base gravable pura
        total_exen = round(total_orig - total_grav, 2)  # resto exento

        # Fila de lógica: copia la fila original con overrides puntuales
        def _logica_row(tipo_label, iva_val=None, total_val=None, folio_val=None):
            d = {"Tipo": tipo_label}
            for col in raw_cols:
                d[col] = row[col]
            if iva_val   is not None and c_iva:   d[c_iva]   = iva_val
            if total_val is not None and c_total: d[c_total] = total_val
            if folio_val is not None and c_folio: d[c_folio] = folio_val
            return d

        logica_rows.append(_logica_row("Original"))
        logica_rows.append(_logica_row("Gravada", total_val=total_grav))
        logica_rows.append(_logica_row("Exenta",  iva_val=0.0, total_val=total_exen, folio_val=folio + "E"))

        # Filas Siigo del split
        siigo_gravable.append(_build_siigo_row(folio,       prefijo, fecha, nit, iva,  total_grav, "gravada"))
        siigo_exentas.append( _build_siigo_row(folio + "E", prefijo, fecha, nit, 0.0,  total_exen, "exenta"))

    siigo_gravable_df = pd.DataFrame(siigo_gravable, columns=SIIGO_COLS) if siigo_gravable else pd.DataFrame(columns=SIIGO_COLS)
    siigo_exentas_df  = pd.DataFrame(siigo_exentas,  columns=SIIGO_COLS) if siigo_exentas  else pd.DataFrame(columns=SIIGO_COLS)
    logica_cols       = ["Tipo"] + raw_cols
    logica_mixtas_df  = pd.DataFrame(logica_rows, columns=logica_cols) if logica_rows else pd.DataFrame(columns=logica_cols)

    return df_gravadas, df_exentas, df_mixtas, siigo_gravable_df, siigo_exentas_df, logica_mixtas_df


def ventas_generate_excel(df_dian_raw, df_gravadas, df_exentas, df_mixtas,
                          siigo_gravable_df, siigo_exentas_df, logica_mixtas_df):
    wb = Workbook()
    green_fill  = PatternFill("solid", start_color="C6EFCE", end_color="C6EFCE")
    orange_fill = PatternFill("solid", start_color="FFEB9C", end_color="FFEB9C")

    money_ci = {SIIGO_COLS.index("Valor unitario") + 1,
                SIIGO_COLS.index("Valor Forma de Pago") + 1}

    def _write_dian_sheet(ws, df):
        ws.freeze_panes = "A2"
        headers = df.columns.tolist()
        for ci, h in enumerate(headers, 1):
            _header_style(ws.cell(row=1, column=ci, value=h))
            ws.column_dimensions[get_column_letter(ci)].width = max(len(str(h)) + 2, 14)
        for ri, row_data in enumerate(df.itertuples(index=False), 2):
            for ci, val in enumerate(row_data, 1):
                _body_style(ws.cell(row=ri, column=ci, value=val))

    def _write_siigo_sheet(ws, df):
        ws.freeze_panes = "A2"
        for ci, h in enumerate(SIIGO_COLS, 1):
            _header_style(ws.cell(row=1, column=ci, value=h))
            ws.column_dimensions[get_column_letter(ci)].width = max(len(h) + 2, 16)
        for ri, row_data in enumerate(df.itertuples(index=False), 2):
            for ci in range(1, len(SIIGO_COLS) + 1):
                val = row_data[ci - 1]
                cell = ws.cell(row=ri, column=ci, value=val)
                if ci in money_ci and val is not None:
                    _money(cell)
                else:
                    _body_style(cell)

    # Hoja 1: data_cruda_dian
    ws1 = wb.active
    ws1.title = "data_cruda_dian"
    _write_dian_sheet(ws1, df_dian_raw)

    # Hoja 2: exentas (formato Siigo)
    ws2 = wb.create_sheet("exentas")
    _write_siigo_sheet(ws2, siigo_exentas_df)

    # Hoja 3: gravable (formato Siigo)
    ws3 = wb.create_sheet("gravable")
    _write_siigo_sheet(ws3, siigo_gravable_df)

    # Hoja 4: mixtas (datos crudos DIAN)
    ws4 = wb.create_sheet("mixtas")
    _write_dian_sheet(ws4, df_mixtas)

    # Hoja 5: logica-mixtas (Original + Gravada + Exenta por cada mixta)
    ws5 = wb.create_sheet("logica-mixtas")
    _write_dian_sheet(ws5, logica_mixtas_df)
    n_cols = len(logica_mixtas_df.columns)
    for ri in range(2, ws5.max_row + 1):
        tipo_val = ws5.cell(row=ri, column=1).value
        fill = green_fill if tipo_val == "Gravada" else orange_fill if tipo_val == "Exenta" else None
        if fill:
            for ci in range(1, n_cols + 1):
                ws5.cell(row=ri, column=ci).fill = fill

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()


def render_ventas(base_dir):
    logo_juga = os.path.join(base_dir, "logo_transparente.png")
    if os.path.exists(logo_juga):
        st.image(logo_juga, width=320)

    st.title("Registro de Ventas DIAN → Siigo")
    st.caption("Sube el archivo de ventas descargado de la DIAN → obtén el archivo listo para importar en Siigo Cloud.")
    st.divider()

    uploaded = st.file_uploader(
        "Cargar archivo DIAN (.ods, .xlsx o .csv)",
        type=["ods", "xlsx", "xls", "csv"],
        label_visibility="collapsed",
    )
    if not uploaded:
        return

    df_dian = ventas_load(uploaded)
    if df_dian is None:
        return

    df_gravadas, df_exentas, df_mixtas, siigo_gravable_df, siigo_exentas_df, logica_mixtas_df = ventas_process(df_dian)

    # Métricas
    n_grav_puras = len(df_gravadas)
    n_exen_puras = len(df_exentas)
    n_mixtas     = len(df_mixtas)
    n_siigo_grav = len(siigo_gravable_df)
    n_siigo_exen = len(siigo_exentas_df)
    total_gravable = siigo_gravable_df["Valor Forma de Pago"].apply(parse_currency).sum()
    total_exento   = siigo_exentas_df["Valor Forma de Pago"].apply(parse_currency).sum()

    c1, c2, c3 = st.columns(3)
    c1.metric("Facturas 100% Gravadas", f"{n_grav_puras:,}")
    c2.metric("Facturas 100% Exentas",  f"{n_exen_puras:,}")
    c3.metric("Facturas Mixtas",        f"{n_mixtas:,}")

    c4, c5, c6 = st.columns(3)
    c4.metric("Filas Siigo Gravable", f"{n_siigo_grav:,}")
    c5.metric("Filas Siigo Exento",   f"{n_siigo_exen:,}")
    c6.metric("Total General",        f"${(total_gravable + total_exento):,.0f}")
    st.divider()

    # Vista previa
    display_cols = [
        "Consecutivo", "Código centro/subcentro de costos",
        "Fecha de elaboración", "Código producto",
        "Valor unitario", "Valor Forma de Pago",
    ]

    def _fmt(df):
        disp = df[display_cols].copy()
        disp["Valor unitario"]      = disp["Valor unitario"].apply(lambda x: f"${float(x):,.2f}" if x is not None else "")
        disp["Valor Forma de Pago"] = disp["Valor Forma de Pago"].apply(lambda x: f"${float(x):,.2f}" if x is not None else "")
        return disp

    with st.expander(f"Ver Gravables ({n_siigo_grav} filas Siigo)", expanded=False):
        st.dataframe(_fmt(siigo_gravable_df), use_container_width=True, hide_index=True)

    with st.expander(f"Ver Exentas ({n_siigo_exen} filas Siigo)", expanded=False):
        st.dataframe(_fmt(siigo_exentas_df), use_container_width=True, hide_index=True)

    st.divider()
    nombre_base = uploaded.name.rsplit(".", 1)[0]
    excel_bytes = ventas_generate_excel(
        df_dian, df_gravadas, df_exentas, df_mixtas,
        siigo_gravable_df, siigo_exentas_df, logica_mixtas_df,
    )
    st.download_button(
        label="⬇️ Descargar Excel (5 hojas)",
        data=excel_bytes,
        file_name=f"{nombre_base}_siigo.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
        type="primary",
    )


# ─────────────────────────────────────────────
# MAIN NAVIGATION
# ─────────────────────────────────────────────

_base_dir = os.path.dirname(os.path.abspath(__file__))

with st.sidebar:
    _logo_sidebar = os.path.join(_base_dir, "logo_transparente.png")
    if os.path.exists(_logo_sidebar):
        st.image(_logo_sidebar, use_container_width=True)

    st.markdown("## Módulos")
    modulo = st.radio(
        label="",
        options=["📥 Adquiriencias Banco de Bogotá", "🧾 Registro de Ventas DIAN"],
        label_visibility="collapsed",
    )
    st.divider()
    st.caption("Automatización Contabilidad\nJugando y Educando SAS")

if modulo == "📥 Adquiriencias Banco de Bogotá":
    render_adquiriencias(_base_dir)
else:
    render_ventas(_base_dir)
