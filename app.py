import streamlit as st
import pandas as pd
import io
import os
import re
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ─────────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────────
st.set_page_config(
    page_title="Adquiriencias Banco de Bogotá",
    page_icon="🏦",
    layout="wide",
)

ACCOUNT_CODES = {
    "Caja":                  1105,
    "Reteiva":               135517,
    "Reteica":               135518,
    "Retefuente":            135515,
    "Comisiones bancarias":  5305,
    "Banco de Bogotá":       111050,
}

# Retención rates
RETEIVA_RATE    = 15      # ReteIVA  = 15% del IVA base
RETEICA_RATE    = 4.14    # ReteICA  = 4.14‰ de la base ICA
RETEFUENTE_RATE = 1.5     # Retefuente = 1.5% de la base

# Styles
BLUE_DARK  = "1F4E79"
BLUE_LIGHT = "BDD7EE"
WHITE      = "FFFFFF"

# ─────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────

def normalize_col(name: str) -> str:
    """Strip, collapse whitespace, replace non-breaking spaces."""
    return re.sub(r"\s+", " ", str(name).strip().replace("\xa0", " "))


def parse_currency(val) -> float:
    """'$1,234,567.00'  →  1234567.0"""
    if isinstance(val, (int, float)):
        return float(val)
    if isinstance(val, str):
        try:
            return float(val.replace("$", "").replace(",", "").strip())
        except ValueError:
            return 0.0
    return 0.0


def find_col(cols, *keywords) -> str | None:
    """Return first column whose name contains ANY of the keywords (case-insensitive)."""
    for kw in keywords:
        for col in cols:
            if kw.lower() in col.lower():
                return col
    return None


def find_valor_iva(cols) -> str | None:
    """Find 'Valor IVA' specifically – must contain 'valor' AND 'iva', NOT 'comis'."""
    for col in cols:
        low = col.lower()
        if "iva" in low and "valor" in low and "comis" not in low:
            return col
    return None


def load_csv(file) -> pd.DataFrame | None:
    """Read CSV with latin-1 encoding (Banco de Bogotá standard), all cols as str."""
    try:
        file.seek(0)
        df = pd.read_csv(file, encoding="latin-1", dtype=str)
        df.columns = [normalize_col(c) for c in df.columns]
        return df
    except Exception as e:
        st.error(f"Error leyendo el archivo: {e}")
        return None


# ─────────────────────────────────────────────
# CORE PROCESSING
# ─────────────────────────────────────────────

def process(df_raw: pd.DataFrame):
    cols = df_raw.columns.tolist()

    # ── Column mapping ──────────────────────────────────────────────────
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

    pivot_money_cols = [
        c for c in [c_iva, c_propina, c_total, c_descuento, c_iva_com,
                    c_retefuente, c_reteiva, c_neto, c_reteica, c_venta]
        if c is not None
    ]

    PIVOT_LABELS = {
        c_iva:        "Valor IVA",
        c_propina:    "Valor Propina",
        c_total:      "Valor Total",
        c_descuento:  "Valor Descuento",
        c_iva_com:    "Iva Comisión",
        c_retefuente: "Valor Retefuente",
        c_reteiva:    "Valor ReteIva",
        c_neto:       "Valor Neto Abonado",
        c_reteica:    "Valor ReteICA",
        c_venta:      "Valor Venta",
    }

    # ── Parse monetary columns ─────────────────────────────────────────
    df = df_raw.copy()
    for col in pivot_money_cols:
        df[col] = df[col].apply(parse_currency)
    df[c_codigo] = df[c_codigo].str.strip()

    # ── Pivot table ───────────────────────────────────────────────────
    pivot = (
        df.groupby(c_codigo)[pivot_money_cols]
        .sum()
        .reset_index()
        .rename(columns={c_codigo: "Código Establecimiento", **PIVOT_LABELS})
    )
    pivot = pivot.sort_values("Código Establecimiento").reset_index(drop=True)

    # ── Totals from pivot ─────────────────────────────────────────────
    T = pivot.sum(numeric_only=True)

    vt   = T.get("Valor Total",       0)
    ri   = T.get("Valor ReteIva",     0)
    rc   = T.get("Valor ReteICA",     0)
    rf   = T.get("Valor Retefuente",  0)
    desc = T.get("Valor Descuento",   0)
    banco = vt - ri - rc - rf - desc

    # ── Accounting table ──────────────────────────────────────────────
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


# ─────────────────────────────────────────────
# EXCEL GENERATION
# ─────────────────────────────────────────────

def _header_style(cell, bg=BLUE_DARK, fg=WHITE):
    cell.font      = Font(name="Arial", size=10, bold=True, color=fg)
    cell.fill      = PatternFill("solid", start_color=bg, end_color=bg)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _body_style(cell, bold=False):
    cell.font = Font(name="Arial", size=10, bold=bold)


def _money(cell, bold=False):
    _body_style(cell, bold=bold)
    cell.number_format = '#,##0'
    cell.alignment = Alignment(horizontal="right")


def generate_excel(df_raw: pd.DataFrame, pivot: pd.DataFrame, accounting: pd.DataFrame) -> bytes:
    wb = Workbook()

    # ════════════════════════════════════════
    # Sheet 1 – data_cruda
    # ════════════════════════════════════════
    ws1 = wb.active
    ws1.title = "data_cruda"
    ws1.freeze_panes = "A2"

    headers = df_raw.columns.tolist()
    for ci, h in enumerate(headers, 1):
        _header_style(ws1.cell(row=1, column=ci, value=h))
        ws1.column_dimensions[get_column_letter(ci)].width = max(len(h) + 2, 14)

    for ri, row in enumerate(df_raw.itertuples(index=False), 2):
        for ci, val in enumerate(row, 1):
            cell = ws1.cell(row=ri, column=ci, value=val)
            _body_style(cell)

    # ════════════════════════════════════════
    # Sheet 2 – tabla_dinamica
    # ════════════════════════════════════════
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

    # Total row
    total_row = len(pivot) + 2
    total_fill = PatternFill("solid", start_color=BLUE_LIGHT, end_color=BLUE_LIGHT)
    total_cell = ws2.cell(row=total_row, column=1, value="Total general")
    _body_style(total_cell, bold=True)
    total_cell.fill = total_fill

    for ci in range(2, len(p_cols) + 1):
        col_letter = get_column_letter(ci)
        cell = ws2.cell(row=total_row, column=ci)
        cell.value = f"=SUM({col_letter}2:{col_letter}{total_row - 1})"
        _money(cell, bold=True)
        cell.fill = total_fill

    ws2.column_dimensions["A"].width = 26
    for ci in range(2, len(p_cols) + 1):
        ws2.column_dimensions[get_column_letter(ci)].width = 22

    # ════════════════════════════════════════
    # Sheet 3 – sigo_output
    # ════════════════════════════════════════
    ws3 = wb.create_sheet("sigo_output")

    acc_headers = ["Cuenta", "Código", "Débito", "Crédito", "Ajuste Discriminación"]
    for ci, h in enumerate(acc_headers, 1):
        _header_style(ws3.cell(row=1, column=ci, value=h))

    total_fill = PatternFill("solid", start_color=BLUE_LIGHT, end_color=BLUE_LIGHT)

    for ri, row in enumerate(accounting.itertuples(index=False), 2):
        is_total = row.Cuenta == "Total"

        for ci in range(1, 6):
            val = row[ci - 1]
            cell = ws3.cell(row=ri, column=ci, value=val)

            if is_total:
                cell.fill = total_fill

            if ci == 1:
                _body_style(cell, bold=is_total)
            elif ci == 2:
                _body_style(cell, bold=is_total)
                cell.alignment = Alignment(horizontal="center")
            else:
                if val is not None:
                    _money(cell, bold=is_total)
                else:
                    _body_style(cell, bold=is_total)

            if is_total:
                cell.fill = total_fill

    ws3.column_dimensions["A"].width = 26
    ws3.column_dimensions["B"].width = 14
    ws3.column_dimensions["C"].width = 20
    ws3.column_dimensions["D"].width = 20
    ws3.column_dimensions["E"].width = 28

    # ── Save ──────────────────────────────────────────────────────────
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()


# ─────────────────────────────────────────────
# STREAMLIT UI
# ─────────────────────────────────────────────

# ── Header con logos ─────────────────────────────────────────────────
_base = os.path.dirname(os.path.abspath(__file__))
_logo_juga  = os.path.join(_base, "logo_transparente.png")
_logo_banco = os.path.join(_base, "Banco_de_Bogotá_logo.svg.png")

col_logo1, col_titulo, col_logo2 = st.columns([2, 4, 2])

with col_logo1:
    if os.path.exists(_logo_juga):
        st.image(_logo_juga, use_container_width=True)

with col_titulo:
    st.markdown(
        "<h2 style='text-align:center; margin-top:16px;'>Adquiriencias Banco de Bogotá</h2>"
        "<p style='text-align:center; color:gray;'>Sube el CSV del banco → tabla contable lista para Sigo</p>",
        unsafe_allow_html=True,
    )

with col_logo2:
    if os.path.exists(_logo_banco):
        st.image(_logo_banco, use_container_width=True)

st.divider()

uploaded = st.file_uploader("Cargar archivo CSV", type=["csv"], label_visibility="collapsed")

if uploaded:
    df_raw = load_csv(uploaded)
    if df_raw is None:
        st.stop()

    df, pivot, accounting = process(df_raw)

    # ── Header metrics ────────────────────────────────────────────────
    total_transacciones = len(df)
    valor_total_sum = accounting.loc[accounting["Cuenta"] == "Caja", "Crédito"].values[0]
    neto_banco      = accounting.loc[accounting["Cuenta"] == "Banco de Bogotá", "Débito"].values[0]

    col1, col2, col3 = st.columns(3)
    col1.metric("Transacciones", f"{total_transacciones:,}")
    col2.metric("Valor Total Ventas", f"${valor_total_sum:,.0f}")
    col3.metric("Neto Abonado Banco", f"${neto_banco:,.0f}")

    st.divider()

    # ── Balance check ─────────────────────────────────────────────────
    debito_total  = accounting.loc[accounting["Cuenta"] == "Total", "Débito"].values[0]
    credito_total = accounting.loc[accounting["Cuenta"] == "Total", "Crédito"].values[0]
    cuadre_ok = abs(debito_total - credito_total) < 1

    if cuadre_ok:
        st.success(f"✅ Cuadre contable correcto — Total: ${debito_total:,.0f}")
    else:
        st.error(f"❌ Descuadre detectado — Débito: ${debito_total:,.0f} | Crédito: ${credito_total:,.0f}")

    # ── Accounting table ──────────────────────────────────────────────
    st.subheader("Tabla Contable Sigo")

    def fmt_num(val):
        if val is None or (isinstance(val, float) and pd.isna(val)):
            return ""
        return f"${val:,.0f}"

    def fmt_code(val):
        if val is None or (isinstance(val, float) and pd.isna(val)):
            return ""
        return str(int(val))

    display = accounting.copy()
    display["Código"]                = display["Código"].apply(fmt_code)
    display["Débito"]                = display["Débito"].apply(fmt_num)
    display["Crédito"]               = display["Crédito"].apply(fmt_num)
    display["Ajuste Discriminación"] = display["Ajuste Discriminación"].apply(fmt_num)

    # Highlight total row
    def highlight_total(row):
        if row["Cuenta"] == "Total":
            return ["background-color: #BDD7EE; font-weight: bold"] * len(row)
        return [""] * len(row)

    styled = display.style.apply(highlight_total, axis=1)
    st.dataframe(styled, use_container_width=True, hide_index=True)

    # ── Pivot expander ────────────────────────────────────────────────
    with st.expander("Ver tabla dinámica por establecimiento"):
        money_cols = [c for c in pivot.columns if c != "Código Establecimiento"]
        display_pivot = pivot.copy()
        for col in money_cols:
            display_pivot[col] = display_pivot[col].apply(lambda x: f"${x:,.0f}")
        st.dataframe(display_pivot, use_container_width=True, hide_index=True)

    st.divider()

    # ── Download ──────────────────────────────────────────────────────
    excel_bytes = generate_excel(df_raw, pivot, accounting)
    output_name = uploaded.name.replace(".csv", "_sigo.xlsx")

    st.download_button(
        label="⬇️ Descargar Excel",
        data=excel_bytes,
        file_name=output_name,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
        type="primary",
    )
