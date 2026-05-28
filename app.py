# ============================================================
# PE Comparable Beta & WACC Engine — Streamlit Cloud Version
# ============================================================

import streamlit as st
import openpyxl
import os

# ============================================================
# PAGE CONFIG
# ============================================================
st.set_page_config(
    page_title="PE WACC Engine",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ============================================================
# CUSTOM CSS
# ============================================================
st.markdown("""
<style>
html, body, [class*="css"] {
    background-color: #0a0e1a;
    color: #e0e6f0;
    font-family: 'Segoe UI', Arial, sans-serif;
}

.block-container {
    background-color: #0a0e1a;
    padding-top: 1.5rem;
    padding-bottom: 2rem;
}

[data-testid="stSidebar"] {
    background-color: #0d1224;
    border-right: 1px solid #1e2a45;
}

[data-testid="stSidebar"] * {
    color: #c8d4e8 !important;
}

.sidebar-section {
    background: linear-gradient(90deg, #162040 0%, #0d1224 100%);
    border-left: 3px solid #1e6eb5;
    padding: 6px 10px;
    margin: 14px 0 8px 0;
    border-radius: 3px;
    font-size: 0.72rem;
    text-transform: uppercase;
    color: #4a9edd !important;
    font-weight: 700;
}

input[type="number"], input[type="text"] {
    background-color: #111826 !important;
    border: 1px solid #1e3050 !important;
    border-radius: 4px !important;
    color: #e0e6f0 !important;
}

.stButton > button {
    background: linear-gradient(135deg, #1a4f8a 0%, #0d3060 100%);
    color: #ffffff;
    border-radius: 5px;
    font-weight: 700;
    width: 100%;
}

.kpi-value {
    font-size: 2rem;
    font-weight: 700;
    color: #4a9edd;
}

.kpi-value-green {
    color: #40d080;
}

.section-title {
    font-size: 0.8rem;
    text-transform: uppercase;
    color: #4a7aaa;
    font-weight: 700;
}

.styled-table {
    width: 100%;
    border-collapse: collapse;
    font-size: 0.85rem;
}

.styled-table th {
    background: #111e35;
    color: #4a9edd;
    padding: 8px;
}

.styled-table td {
    padding: 8px;
    border-bottom: 1px solid #1e3050;
    color: #c0d0e4;
}

#MainMenu {visibility: hidden;}
footer {visibility: hidden;}
header {visibility: hidden;}
</style>
""", unsafe_allow_html=True)

# ============================================================
# EXCEL CONFIG
# ============================================================
EXCEL_FILE = os.path.join(os.path.dirname(__file__), "PE_WACC_Engine.xlsx")

COMP_CELLS = {
    1: {"beta": "D3", "de": "F3"},
    2: {"beta": "D4", "de": "F4"},
    3: {"beta": "D5", "de": "F5"},
    4: {"beta": "D6", "de": "F6"},
    5: {"beta": "D7", "de": "F7"},
}

TAX_CELL = "C12"
DE_CELL  = "C13"
RFR_CELL = "C14"
MRP_CELL = "C15"
COD_CELL = "C17"

# ============================================================
# ENGINE
# ============================================================
def _write_inputs(comp_data, tax_rate, target_de, rfr, mrp, cod):
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb.active

    for i, d in comp_data.items():
        ws[COMP_CELLS[i]["beta"]] = d["beta"]
        ws[COMP_CELLS[i]["de"]] = d["de"]

    ws[TAX_CELL] = tax_rate / 100
    ws[DE_CELL]  = target_de
    ws[RFR_CELL] = rfr / 100
    ws[MRP_CELL] = mrp / 100
    ws[COD_CELL] = cod / 100

    wb.save(EXCEL_FILE)


def _compute(comp_data, tax_rate, target_de, rfr, mrp, cod):
    t = tax_rate / 100
    rfr_d = rfr / 100
    mrp_d = mrp / 100
    cod_d = cod / 100

    unlevered = []

    for d in comp_data.values():
        ub = d["beta"] / (1 + (1 - t) * d["de"])
        unlevered.append(ub)

    avg_ub = sum(unlevered) / len(unlevered)

    relevered = avg_ub * (1 + (1 - t) * target_de)

    cost_equity = rfr_d + relevered * mrp_d

    equity_w = 1 / (1 + target_de)
    debt_w   = target_de / (1 + target_de)

    wacc = equity_w * cost_equity + debt_w * cod_d * (1 - t)

    return {
        "avg_unlevered_beta": avg_ub,
        "relevered_beta": relevered,
        "cost_of_equity": cost_equity,
        "wacc": wacc,
    }


def run_valuation(comp_data, tax_rate, target_de, rfr, mrp, cod):
    if not os.path.exists(EXCEL_FILE):
        st.error("Excel file not found in project folder.")
        return None

    _write_inputs(comp_data, tax_rate, target_de, rfr, mrp, cod)

    return _compute(comp_data, tax_rate, target_de, rfr, mrp, cod)

# ============================================================
# UI
# ============================================================
st.title("📊 PE WACC Engine")

with st.sidebar:
    st.header("Inputs")

    tax_rate = st.number_input("Tax Rate (%)", value=25.0)
    rfr = st.number_input("Risk Free Rate (%)", value=7.0)
    mrp = st.number_input("Market Risk Premium (%)", value=5.0)
    target_de = st.number_input("Target D/E", value=0.7)
    cod = st.number_input("Cost of Debt (%)", value=9.0)

    st.subheader("Comparables")

    comp_data = {}

    for i in range(1, 6):
        st.markdown(f"Comparable {i}")
        beta = st.number_input(f"Beta {i}", key=f"b{i}", value=1.2 + i*0.1)
        de = st.number_input(f"D/E {i}", key=f"d{i}", value=0.5 + i*0.1)
        comp_data[i] = {"beta": beta, "de": de}

    run = st.button("Run Model")

# ============================================================
# OUTPUT
# ============================================================
if run:
    results = run_valuation(comp_data, tax_rate, target_de, rfr, mrp, cod)

    if results:
        st.subheader("Results")

        col1, col2, col3, col4 = st.columns(4)

        col1.metric("Avg Unlevered Beta", f"{results['avg_unlevered_beta']:.3f}")
        col2.metric("Relevered Beta", f"{results['relevered_beta']:.3f}")
        col3.metric("Cost of Equity", f"{results['cost_of_equity']*100:.2f}%")
        col4.metric("WACC", f"{results['wacc']*100:.2f}%")

        st.success("Model run successfully!")