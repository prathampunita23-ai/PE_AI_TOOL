# ============================================================
# PE Comparable Beta & WACC Engine — Streamlit Frontend
# ============================================================
# COMPLETE REWRITE: Fresh, clean, no problematic sections
# ============================================================

import streamlit as st
import openpyxl
import os
import time

# ============================================================
# PAGE CONFIG (FIRST CALL)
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

[data-testid="stSidebar"] .stNumberInput label,
[data-testid="stSidebar"] .stTextInput label {
    color: #7a9bc4 !important;
    font-size: 0.75rem;
    text-transform: uppercase;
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

input[type="number"]:focus, input[type="text"]:focus {
    border-color: #1e6eb5 !important;
    box-shadow: 0 0 0 2px rgba(30,110,181,0.25) !important;
}

.stButton > button {
    background: linear-gradient(135deg, #1a4f8a 0%, #0d3060 100%);
    color: #ffffff;
    border: 1px solid #2a6aad;
    border-radius: 5px;
    font-size: 0.9rem;
    font-weight: 700;
    padding: 0.55rem 1.6rem;
    width: 100%;
    text-transform: uppercase;
}

.stButton > button:hover {
    background: linear-gradient(135deg, #2060a8 0%, #154080 100%);
    border-color: #4a9edd;
}

.kpi-card {
    border-radius: 8px;
    padding: 22px 20px;
    margin-bottom: 6px;
    position: relative;
    overflow: hidden;
}

.kpi-card-primary {
    background: linear-gradient(135deg, #0d2a55 0%, #0a1e3f 100%);
    border: 1px solid #1e4a8a;
}

.kpi-card-highlight {
    background: linear-gradient(135deg, #102d1a 0%, #0a1e12 100%);
    border: 1px solid #1a5e30;
}

.kpi-label {
    font-size: 0.68rem;
    text-transform: uppercase;
    color: #6a8ab0;
    margin-bottom: 8px;
    font-weight: 600;
}

.kpi-value {
    font-size: 2.4rem;
    font-weight: 700;
    line-height: 1;
    margin-bottom: 6px;
    color: #4a9edd;
}

.kpi-value-green {
    color: #40d080;
}

.kpi-accent-bar {
    position: absolute;
    top: 0; left: 0;
    width: 4px; height: 100%;
}

.kpi-accent-blue { background: #1e6eb5; }
.kpi-accent-green { background: #20a050; }

.section-header {
    border-bottom: 1px solid #1e2a45;
    padding-bottom: 8px;
    margin-bottom: 18px;
    margin-top: 10px;
}

.section-title {
    font-size: 0.72rem;
    text-transform: uppercase;
    color: #4a7aaa;
    font-weight: 700;
}

.styled-table {
    width: 100%;
    border-collapse: collapse;
    font-size: 0.82rem;
    margin-top: 6px;
}

.styled-table th {
    background: #111e35;
    color: #4a9edd;
    padding: 8px 12px;
    text-align: left;
    font-size: 0.68rem;
    text-transform: uppercase;
    border-bottom: 1px solid #1e3050;
}

.styled-table td {
    padding: 7px 12px;
    border-bottom: 1px solid #121e30;
    color: #c0d0e4;
}

.styled-table tr:hover td { background: #111e35; }

.assumption-pill {
    display: inline-block;
    background: #111e35;
    border: 1px solid #1e3050;
    border-radius: 4px;
    padding: 5px 12px;
    margin: 3px 4px;
    font-size: 0.78rem;
    color: #a0b8d8;
}

.assumption-pill span { color: #4a9edd; font-weight: 600; }

#MainMenu { visibility: hidden; }
footer { visibility: hidden; }
header { visibility: hidden; }
</style>
""", unsafe_allow_html=True)

# ============================================================
# EXCEL CELL MAPPING
# ============================================================
COMP_CELLS = {
    1: {"beta": "D3",  "de": "F3"},
    2: {"beta": "D4",  "de": "F4"},
    3: {"beta": "D5",  "de": "F5"},
    4: {"beta": "D6",  "de": "F6"},
    5: {"beta": "D7",  "de": "F7"},
}

TAX_CELL  = "C12"
DE_CELL   = "C13"
RFR_CELL  = "C14"
EMR_CELL  = "C15"
COD_CELL  = "C17"

OUT_AVG_UNLEVERED = "E30"
OUT_RELEVERED     = "E31"
OUT_COE           = "E32"
OUT_WACC          = "E33"

# Absolute path to Excel file - works from any directory
EXCEL_FILE = os.path.join(os.path.dirname(__file__), "PE_WACC_Engine.xlsx")


# ============================================================
# RECALC ENGINE - THREE LAYERS
# ============================================================

def _write_inputs_openpyxl(comp_data, tax_rate, target_de, rfr, emr, cod):
    """Write inputs to Excel file"""
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb.active

    for i, data in comp_data.items():
        ws[COMP_CELLS[i]["beta"]] = data["beta"]
        ws[COMP_CELLS[i]["de"]]   = data["de"]

    ws[TAX_CELL] = tax_rate / 100
    ws[DE_CELL]  = target_de
    ws[RFR_CELL] = rfr / 100
    ws[EMR_CELL] = (rfr + emr) / 100
    ws[COD_CELL] = cod / 100

    wb.save(EXCEL_FILE)
    return os.path.abspath(EXCEL_FILE)


def _recalc_via_win32com(abs_path):
    """Layer 1: Use win32com to recalculate via real Excel"""
    try:
        import win32com.client
        import pythoncom

        pythoncom.CoInitialize()
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        try:
            wb = excel.Workbooks.Open(abs_path)
            excel.CalculateFull()
            time.sleep(0.5)
            wb.Save()
            wb.Close(SaveChanges=False)
            return True
        finally:
            excel.Quit()
            pythoncom.CoUninitialize()

    except:
        return False


def _recalc_via_xlwings(abs_path):
    """Layer 2: Use xlwings as fallback"""
    try:
        import xlwings as xw

        app = xw.App(visible=False, add_book=False)
        app.display_alerts = False

        try:
            wb = app.books.open(abs_path)
            app.calculate()
            time.sleep(0.5)
            wb.save()
            wb.close()
            return True
        finally:
            app.quit()

    except:
        return False


def _read_outputs_openpyxl(comp_data, tax_rate, target_de, rfr, emr, cod):
    """Read output cells after recalc"""
    wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
    ws = wb.active

    avg_ub = ws[OUT_AVG_UNLEVERED].value
    rlb    = ws[OUT_RELEVERED].value
    coe    = ws[OUT_COE].value
    wacc   = ws[OUT_WACC].value

    if all(isinstance(v, (int, float)) for v in [avg_ub, rlb, coe, wacc]):
        return {
            "avg_unlevered_beta": float(avg_ub),
            "relevered_beta":     float(rlb),
            "cost_of_equity":     float(coe),
            "wacc":               float(wacc),
        }

    return None


def _compute_via_python(comp_data, tax_rate, target_de, rfr, emr, cod):
    """Layer 3: Python fallback - always works"""
    t   = tax_rate / 100
    rfr_d = rfr / 100
    mrp_d = emr / 100
    cod_d = cod / 100

    unlevered_betas = []
    for d in comp_data.values():
        ub = d["beta"] / (1 + (1 - t) * d["de"])
        unlevered_betas.append(ub)

    non_zero = [u for u in unlevered_betas if u != 0]
    avg_ub = sum(non_zero) / len(non_zero) if non_zero else 0.0

    relevered = avg_ub * (1 + (1 - t) * target_de)
    coe = rfr_d + relevered * mrp_d

    ew = 1 / (1 + target_de)
    dw = target_de / (1 + target_de)
    wacc = dw * cod_d * (1 - t) + ew * coe

    return {
        "avg_unlevered_beta": avg_ub,
        "relevered_beta":     relevered,
        "cost_of_equity":     coe,
        "wacc":               wacc,
    }


def run_valuation(comp_data, tax_rate, target_de, rfr, emr, cod):
    """Main orchestration function"""
    
    if not os.path.exists(EXCEL_FILE):
        st.error(f"❌ Cannot find '{EXCEL_FILE}'. Make sure it's in the same folder as app.py.")
        return None

    # Write inputs
    abs_path = _write_inputs_openpyxl(comp_data, tax_rate, target_de, rfr, emr, cod)

    # Try recalc methods
    if _recalc_via_win32com(abs_path):
        results = _read_outputs_openpyxl(comp_data, tax_rate, target_de, rfr, emr, cod)
        if results:
            return results

    if _recalc_via_xlwings(abs_path):
        results = _read_outputs_openpyxl(comp_data, tax_rate, target_de, rfr, emr, cod)
        if results:
            return results

    # Fallback to Python
    return _compute_via_python(comp_data, tax_rate, target_de, rfr, emr, cod)


# ============================================================
# STREAMLIT MAIN APP
# ============================================================

# Top header
st.markdown("""
<div style="display:flex; align-items:center; margin-bottom:4px;">
    <div style="margin-right:16px; font-size:1.8rem;">📊</div>
    <div>
        <div style="font-size:1.35rem; font-weight:700; color:#e0e6f0;">
            PE COMPARABLE BETA &amp; WACC ENGINE
        </div>
        <div style="font-size:0.72rem; color:#4a7aaa; text-transform:uppercase;">
            Private Equity Analytics Platform · Institutional Grade
        </div>
    </div>
</div>
<hr style="border:none; border-top:1px solid #1e2a45; margin:10px 0 18px 0;">
""", unsafe_allow_html=True)

# ============================================================
# SIDEBAR
# ============================================================
with st.sidebar:
    st.markdown("""
    <div style="text-align:center; padding: 10px 0 16px 0;">
        <div style="font-size:1rem; font-weight:700; color:#4a9edd;">
            ⚙ INPUT PANEL
        </div>
        <div style="font-size:0.68rem; color:#4a6a90;">
            CONFIGURE ASSUMPTIONS
        </div>
    </div>
    """, unsafe_allow_html=True)

    # Static Assumptions
    st.markdown('<div class="sidebar-section">📌 Static Assumptions</div>', unsafe_allow_html=True)

    tax_rate = st.number_input(
        "Tax Rate (%)",
        min_value=0.0, max_value=60.0, value=25.17, step=0.1,
        help="Effective corporate tax rate"
    )
    rfr = st.number_input(
        "Risk-Free Rate (%)",
        min_value=0.0, max_value=20.0, value=6.996, step=0.1,
        help="10-year government bond yield"
    )
    mrp = st.number_input(
        "Market Risk Premium (%)",
        min_value=0.0, max_value=20.0, value=3.214, step=0.1,
        help="Expected excess market return"
    )

    # Target Company
    st.markdown('<div class="sidebar-section">🎯 Target Company</div>', unsafe_allow_html=True)

    target_name = st.text_input("Target Company Name", value="Target Co.")
    target_de   = st.number_input(
        "Target D/E Ratio",
        min_value=0.0, max_value=10.0, value=0.70, step=0.05,
        help="Target capital structure D/E ratio"
    )
    cod = st.number_input(
        "Cost of Debt (%)",
        min_value=0.0, max_value=30.0, value=9.00, step=0.1,
        help="Pre-tax cost of debt"
    )

    # Comparable Companies
    st.markdown('<div class="sidebar-section">🏢 Comparable Companies</div>', unsafe_allow_html=True)

    comp_defaults = [
        ("Comparable A", 1.20, 0.50),
        ("Comparable B", 1.30, 0.60),
        ("Comparable C", 1.40, 0.70),
        ("Comparable D", 1.50, 0.80),
        ("Comparable E", 1.60, 0.90),
    ]

    comp_data = {}
    for i in range(1, 6):
        d = comp_defaults[i-1]
        with st.expander(f"Comparable {i}", expanded=(i == 1)):
            name = st.text_input(f"Name", value=d[0], key=f"name_{i}")
            beta = st.number_input(
                f"Levered Beta",
                min_value=0.0, max_value=5.0, value=d[1], step=0.05,
                key=f"beta_{i}"
            )
            de_r = st.number_input(
                f"D/E Ratio",
                min_value=0.0, max_value=10.0, value=d[2], step=0.05,
                key=f"de_{i}"
            )
            comp_data[i] = {"name": name, "beta": beta, "de": de_r}

    st.markdown("<br>", unsafe_allow_html=True)
    run_btn = st.button("▶  RUN VALUATION", use_container_width=True)


# ============================================================
# SESSION STATE
# ============================================================
if "results" not in st.session_state:
    st.session_state["results"] = None
if "last_inputs" not in st.session_state:
    st.session_state["last_inputs"] = {}

if run_btn:
    with st.spinner("🔄  Writing inputs to Excel and computing WACC…"):
        results = run_valuation(comp_data, tax_rate, target_de, rfr, mrp, cod)
    if results:
        st.session_state["results"] = results
        st.session_state["last_inputs"] = {
            "tax_rate": tax_rate,
            "rfr": rfr,
            "mrp": mrp,
            "cod": cod,
            "target_de": target_de,
            "target_name": target_name,
            "comp_data": comp_data,
        }


# ============================================================
# RESULTS DISPLAY
# ============================================================
results = st.session_state.get("results")

if results is None:
    st.markdown("""
    <div style="
        background: linear-gradient(135deg, #0d1a35 0%, #091224 100%);
        border: 1px solid #1a2a45;
        border-radius: 10px;
        padding: 40px 40px;
        text-align: center;
        margin-top: 40px;
    ">
        <div style="font-size:3rem; margin-bottom:16px;">📊</div>
        <div style="font-size:1.2rem; font-weight:600; color:#a0c4e8; margin-bottom:10px;">
            Configure Inputs &amp; Run Valuation
        </div>
        <div style="font-size:0.85rem; color:#4a6a90; max-width:480px; margin:0 auto; line-height:1.6;">
            Enter your comparable company betas, D/E ratios, and target assumptions
            in the left sidebar, then click <b style="color:#4a9edd;">▶ RUN VALUATION</b>.
        </div>
    </div>
    """, unsafe_allow_html=True)

else:
    inp = st.session_state["last_inputs"]

    # KPI Cards
    st.markdown("""
    <div class="section-header">
        <span class="section-title">📈 Valuation Output — Key Metrics</span>
    </div>
    """, unsafe_allow_html=True)

    c1, c2, c3, c4 = st.columns(4)

    with c1:
        st.markdown(f"""
        <div class="kpi-card kpi-card-primary">
            <div class="kpi-accent-bar kpi-accent-blue"></div>
            <div class="kpi-label">Avg Unlevered Beta</div>
            <div class="kpi-value">{results["avg_unlevered_beta"]:.4f}</div>
        </div>
        """, unsafe_allow_html=True)

    with c2:
        st.markdown(f"""
        <div class="kpi-card kpi-card-primary">
            <div class="kpi-accent-bar kpi-accent-blue"></div>
            <div class="kpi-label">Relevered Beta</div>
            <div class="kpi-value">{results["relevered_beta"]:.4f}</div>
        </div>
        """, unsafe_allow_html=True)

    with c3:
        st.markdown(f"""
        <div class="kpi-card kpi-card-primary">
            <div class="kpi-accent-bar kpi-accent-blue"></div>
            <div class="kpi-label">Cost of Equity</div>
            <div class="kpi-value">{results["cost_of_equity"]*100:.2f}%</div>
        </div>
        """, unsafe_allow_html=True)

    with c4:
        st.markdown(f"""
        <div class="kpi-card kpi-card-highlight">
            <div class="kpi-accent-bar kpi-accent-green"></div>
            <div class="kpi-label">WACC</div>
            <div class="kpi-value kpi-value-green">{results["wacc"]*100:.2f}%</div>
        </div>
        """, unsafe_allow_html=True)

    st.markdown("<br>", unsafe_allow_html=True)

    # Assumptions
    st.markdown("""
    <div class="section-header">
        <span class="section-title">⚙ Model Assumptions Used</span>
    </div>
    """, unsafe_allow_html=True)

    st.markdown(f"""
    <div style="display:flex; flex-wrap:wrap; gap:6px; margin-bottom:20px;">
        <div class="assumption-pill">Tax Rate: <span>{inp['tax_rate']:.2f}%</span></div>
        <div class="assumption-pill">Risk-Free Rate: <span>{inp['rfr']:.3f}%</span></div>
        <div class="assumption-pill">Market Risk Premium: <span>{inp['mrp']:.3f}%</span></div>
        <div class="assumption-pill">Cost of Debt: <span>{inp['cod']:.2f}%</span></div>
        <div class="assumption-pill">Target D/E: <span>{inp['target_de']:.2f}x</span></div>
        <div class="assumption-pill">Target: <span>{inp['target_name']}</span></div>
    </div>
    """, unsafe_allow_html=True)

    # Comparable table
    st.markdown("""
    <div class="section-header">
        <span class="section-title">🏢 Comparable Company Beta Analysis</span>
    </div>
    """, unsafe_allow_html=True)

    rows_html = ""
    tax = inp["tax_rate"] / 100
    for i, d in inp["comp_data"].items():
        ub = d["beta"] / (1 + (1 - tax) * d["de"])
        rows_html += f"""
        <tr>
            <td>{d['name']}</td>
            <td style="text-align:right;">{d['beta']:.2f}</td>
            <td style="text-align:right;">{d['de']:.2f}x</td>
            <td style="text-align:right; color:#4a9edd;">{ub:.4f}</td>
        </tr>
        """

    avg_ub = results["avg_unlevered_beta"]
    rows_html += f"""
    <tr style="background:#111e35; font-weight:700;">
        <td style="color:#a0c4e8;">Average</td>
        <td></td>
        <td></td>
        <td style="text-align:right; color:#40d080;">{avg_ub:.4f}</td>
    </tr>
    """

    st.markdown(f"""
    <table class="styled-table">
        <thead>
            <tr>
                <th>Company</th>
                <th style="text-align:right;">Levered Beta</th>
                <th style="text-align:right;">D/E Ratio</th>
                <th style="text-align:right;">Unlevered Beta</th>
            </tr>
        </thead>
        <tbody>
            {rows_html}
        </tbody>
    </table>
    """, unsafe_allow_html=True)

    st.markdown("<br>", unsafe_allow_html=True)

    # WACC breakdown
    st.markdown("""
    <div class="section-header">
        <span class="section-title">🧮 WACC Build-Up</span>
    </div>
    """, unsafe_allow_html=True)

    coe  = results["cost_of_equity"]
    wacc = results["wacc"]
    rlb  = results["relevered_beta"]
    de   = inp["target_de"]
    rfr_d = inp["rfr"] / 100
    mrp_d = inp["mrp"] / 100
    cod_d = inp["cod"] / 100
    tax_d = inp["tax_rate"] / 100

    equity_weight = 1 / (1 + de)
    debt_weight   = de / (1 + de)

    st.markdown(f"""
    <table class="styled-table">
        <thead>
            <tr><th>Component</th><th style="text-align:right;">Value</th><th>Notes</th></tr>
        </thead>
        <tbody>
            <tr><td>Risk-Free Rate</td><td style="text-align:right;">{rfr_d*100:.3f}%</td><td>10-yr Govt Bond</td></tr>
            <tr><td>Market Risk Premium</td><td style="text-align:right;">{mrp_d*100:.3f}%</td><td>E[Rm] − Rf</td></tr>
            <tr><td>Relevered Beta</td><td style="text-align:right;">{rlb:.4f}</td><td>Hamada · D/E {de:.2f}x</td></tr>
            <tr><td>Cost of Equity</td><td style="text-align:right; color:#4a9edd;">{coe*100:.2f}%</td><td>Rf + β × MRP</td></tr>
            <tr><td>Cost of Debt</td><td style="text-align:right;">{cod_d*100:.2f}%</td><td>Pre-tax</td></tr>
            <tr><td>After-tax Kd</td><td style="text-align:right;">{cod_d*(1-tax_d)*100:.2f}%</td><td>Kd × (1 − t)</td></tr>
            <tr><td>Equity Weight</td><td style="text-align:right;">{equity_weight*100:.1f}%</td><td>1 / (1 + D/E)</td></tr>
            <tr><td>Debt Weight</td><td style="text-align:right;">{debt_weight*100:.1f}%</td><td>D/E / (1 + D/E)</td></tr>
            <tr style="background:#0d2a1a; font-weight:700; border-top:1px solid #1a5e30;">
                <td style="color:#a0e0b0;">WACC</td>
                <td style="text-align:right; color:#40d080; font-size:1.1rem;">{wacc*100:.2f}%</td>
                <td>We·Ke + Wd·Kd·(1−t)</td>
            </tr>
        </tbody>
    </table>
    """, unsafe_allow_html=True)

    st.markdown("""
    <br>
    <div style="text-align:center; font-size:0.68rem; color:#2a3a55; padding-top:10px; border-top:1px solid #111e35;">
        PE WACC ENGINE · HAMADA EQUATION · CAPM · OPENPYXL + WIN32COM + STREAMLIT
    </div>
    """, unsafe_allow_html=True)
