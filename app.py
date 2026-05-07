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
    "Tipo de comprobante":   "FV",
    "Código producto":       "VENTAS",
    "Identificación vendedor": "MARIA LUISA",
    "Cantidad producto":     1,
    "Código forma de pago":  "CONTADO",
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

def ventas_process(df_dian):
    cols = df_dian.columns.tolist()

    c_folio    = find_col(cols, "Folio")
    c_prefijo  = find_col(cols, "Prefijo")
    c_fecha    = find_col(cols, "Fecha Emisión", "Fecha Emision")
    c_nit      = find_col(cols, "NIT Receptor")
    c_iva      = find_col(cols, "IVA")
    c_total    = find_col(cols, "Total")
    c_estado   = find_col(cols, "Estado")

    # Filter only approved records
    df = df_dian.copy()
    if c_estado:
        df = df[df[c_estado].str.contains("Aprobado", case=False, na=False)].reset_index(drop=True)

    # Parse numeric columns
    for col in [c_iva, c_total]:
        if col:
            df[col] = df[col].apply(parse_currency)

    # Build Siigo output
    rows = []
    for _, row in df.iterrows():
        folio   = row[c_folio]   if c_folio   else ""
        prefijo = row[c_prefijo] if c_prefijo else ""
        fecha   = row[c_fecha]   if c_fecha   else ""
        nit     = row[c_nit]     if c_nit     else ""
        iva     = float(row[c_iva])   if c_iva   else 0.0
        total   = float(row[c_total]) if c_total else 0.0
        valor_unitario = round(total - iva, 2)

        siigo_row = {col: None for col in SIIGO_COLS}
        siigo_row["Tipo de comprobante"]              = SIIGO_FIXED["Tipo de comprobante"]
        siigo_row["Consecutivo"]                      = folio
        siigo_row["Identificación tercero"]           = nit
        siigo_row["Código centro/subcentro de costos"] = prefijo
        siigo_row["Fecha de elaboración"]             = fecha
        siigo_row["Código producto"]                  = SIIGO_FIXED["Código producto"]
        siigo_row["Identificación vendedor"]          = SIIGO_FIXED["Identificación vendedor"]
        siigo_row["Cantidad producto"]                = SIIGO_FIXED["Cantidad producto"]
        siigo_row["Valor unitario"]                   = valor_unitario
        siigo_row["Código forma de pago"]             = SIIGO_FIXED["Código forma de pago"]
        siigo_row["Valor Forma de Pago"]              = total
        rows.append(siigo_row)

    siigo_df = pd.DataFrame(rows, columns=SIIGO_COLS)
    return df, siigo_df

BATCH_SIZE = 500

def ventas_generate_excel(siigo_df):
    wb = Workbook()
    total_fill = PatternFill("solid", start_color=BLUE_LIGHT, end_color=BLUE_LIGHT)

    ws = wb.active
    ws.title = "ventas_siigo"
    ws.freeze_panes = "A2"
    for ci, h in enumerate(SIIGO_COLS, 1):
        _header_style(ws.cell(row=1, column=ci, value=h))
        ws.column_dimensions[get_column_letter(ci)].width = max(len(h) + 2, 16)

    money_ci = {SIIGO_COLS.index("Valor unitario") + 1,
                SIIGO_COLS.index("Valor Forma de Pago") + 1}

    for ri, row in enumerate(siigo_df.itertuples(index=False), 2):
        for ci in range(1, len(SIIGO_COLS) + 1):
            val = row[ci - 1]
            cell = ws.cell(row=ri, column=ci, value=val)
            if ci in money_ci and val is not None:
                _money(cell)
            else:
                _body_style(cell)

    # Totals row
    total_row = len(siigo_df) + 2
    label_ci  = SIIGO_COLS.index("Código producto") + 1
    label_cell = ws.cell(row=total_row, column=label_ci, value="TOTAL")
    _body_style(label_cell, bold=True)
    label_cell.fill = total_fill

    for ci in money_ci:
        col_letter = get_column_letter(ci)
        cell = ws.cell(row=total_row, column=ci)
        cell.value = f"=SUM({col_letter}2:{col_letter}{total_row - 1})"
        _money(cell, bold=True)
        cell.fill = total_fill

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

    df_filtrado, siigo_df = ventas_process(df_dian)

    # Metrics
    n_facturas  = len(siigo_df)
    total_ventas = siigo_df["Valor Forma de Pago"].apply(parse_currency).sum()
    total_base   = siigo_df["Valor unitario"].apply(parse_currency).sum()
    total_iva    = total_ventas - total_base

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Facturas",         f"{n_facturas:,}")
    c2.metric("Total con IVA",    f"${total_ventas:,.0f}")
    c3.metric("Base sin IVA",     f"${total_base:,.0f}")
    c4.metric("IVA",              f"${total_iva:,.0f}")
    st.divider()

    # Display key columns only
    st.subheader("Vista previa — Ventas para Siigo")
    display_cols = [
        "Tipo de comprobante", "Consecutivo", "Identificación tercero",
        "Código centro/subcentro de costos", "Fecha de elaboración",
        "Valor unitario", "Valor Forma de Pago",
    ]
    disp = siigo_df[display_cols].copy()
    disp["Valor unitario"]      = disp["Valor unitario"].apply(lambda x: f"${float(x):,.2f}" if x is not None else "")
    disp["Valor Forma de Pago"] = disp["Valor Forma de Pago"].apply(lambda x: f"${float(x):,.2f}" if x is not None else "")
    st.dataframe(disp, use_container_width=True, hide_index=True)

    st.divider()
    nombre_base = uploaded.name.rsplit(".", 1)[0]
    chunks = [siigo_df.iloc[i:i + BATCH_SIZE] for i in range(0, len(siigo_df), BATCH_SIZE)]
    n_chunks = len(chunks)

    if n_chunks == 1:
        excel_bytes = ventas_generate_excel(chunks[0])
        st.download_button(
            label="⬇️ Descargar Excel para Siigo",
            data=excel_bytes,
            file_name=f"{nombre_base}_siigo.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            type="primary",
        )
    else:
        st.info(
            f"{n_facturas:,} facturas → se generan **{n_chunks} archivos** "
            f"de máximo {BATCH_SIZE} facturas cada uno (límite de Siigo Cloud)."
        )
        for i, chunk in enumerate(chunks, 1):
            inicio = (i - 1) * BATCH_SIZE + 1
            fin    = inicio + len(chunk) - 1
            excel_bytes = ventas_generate_excel(chunk)
            st.download_button(
                label=f"⬇️ Archivo {i} de {n_chunks} — facturas {inicio} a {fin}",
                data=excel_bytes,
                file_name=f"{nombre_base}_siigo_parte{i}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                type="primary",
                key=f"download_ventas_{i}",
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
