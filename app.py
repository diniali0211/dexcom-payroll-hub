import io
import zipfile
from io import BytesIO
from datetime import datetime
from hashlib import sha256

import pandas as pd
import streamlit as st

from payroll_logic import get_engine, get_departments, build_summary, summary_excel_bytes
from invoice_logic import (read_active_totals, build_invoice, export_pdf,
                           department_from_filename, SummaryFileError)

# =========================
# App Config + Styling
# =========================
st.set_page_config(page_title="Dexcom Payroll Hub", layout="wide")

st.markdown("""
<style>
.stApp { background: #f4f6fa; }
.block-container { padding-top: 4rem; max-width: 1350px; }
.app-hero {
    background: linear-gradient(120deg, #1e3a5f 0%, #2d5a8c 60%, #3b82b6 100%);
    color: #fff; border-radius: 14px; padding: 24px 32px; margin-bottom: 18px;
    box-shadow: 0 6px 20px rgba(30,58,95,.25);
}
.app-hero h1 { color: #fff !important; font-size: 1.8rem; margin: 0; padding: 0; font-weight: 700; }
.app-hero p  { color: #dbe7f5; margin: 6px 0 0 0; font-size: .95rem; }

[data-baseweb="tab-list"], [role="tablist"] {
    gap: 6px; background: #fff; padding: 6px; border-radius: 12px;
    box-shadow: 0 1px 3px rgba(0,0,0,.08); border-bottom: none !important;
}
[role="tab"] { cursor: pointer; border-radius: 8px !important; padding: 8px 18px !important; font-weight: 600; }
[role="tab"][aria-selected="true"] { background: #1e3a5f !important; color: #fff !important; }
[role="tab"][aria-selected="true"] p { color: #fff !important; }
[data-baseweb="tab-highlight"], [data-baseweb="tab-border"] { display: none !important; }

[data-testid="stFileUploader"], [data-testid="stExpander"] details {
    background: #fff; border: 1px solid #e3e8ef !important; border-radius: 12px;
    padding: 12px 16px; box-shadow: 0 1px 3px rgba(0,0,0,.05);
}
[data-testid="stFileUploader"] label p { font-weight: 600; color: #1e3a5f; }
[data-testid="stFileUploaderDropzone"] { background: #f8fafc; border: 2px dashed #b9c7d8; border-radius: 10px; }
[data-testid="stFileUploaderDropzone"]:hover { border-color: #1e3a5f; background: #eef3f9; }

.stApp h2, .stApp h3 { color: #1e3a5f; }
.stDownloadButton button, .stButton button, [data-testid="stFormSubmitButton"] button {
    background: #1e3a5f; color: #fff; border: none; border-radius: 8px; padding: 10px 22px; font-weight: 600;
}
.stDownloadButton button:hover, .stButton button:hover { background: #2d5a8c; color: #fff; }
[data-testid="stDataFrame"] { background: #fff; border-radius: 10px; box-shadow: 0 1px 3px rgba(0,0,0,.06); }

[data-testid="stSidebar"] { background: #ffffff; border-right: 1px solid #e3e8ef; }
[data-testid="stSidebar"] h2 {
    font-size: 1.0rem; color: #1e3a5f; text-transform: uppercase; letter-spacing: .04em;
    border-bottom: 2px solid #1e3a5f; padding-bottom: 6px;
}

.kpi { background: #fff; border: 1px solid #e3e8ef; border-radius: 12px; padding: 14px 18px;
       box-shadow: 0 1px 3px rgba(0,0,0,.05); }
.kpi .lbl { color: #64748b; font-size: .8rem; text-transform: uppercase; letter-spacing: .04em; }
.kpi .val { color: #1e3a5f; font-size: 1.5rem; font-weight: 700; margin-top: 2px; }

.steps { display: flex; gap: 8px; margin: 4px 0 18px 0; }
.step { flex: 1; padding: 10px 14px; border-radius: 10px; background: #fff; border: 1px solid #e3e8ef;
        color: #94a3b8; font-weight: 600; font-size: .9rem; }
.step.done { background: #e7f6ec; border-color: #b7e2c4; color: #1f7a3d; }
.step.now  { background: #1e3a5f; border-color: #1e3a5f; color: #fff; }

.total-box { background: #1e3a5f; color: #fff; border-radius: 12px; padding: 16px 20px; margin-top: 8px; }
.total-box .row { display: flex; justify-content: space-between; font-size: .95rem; color: #dbe7f5; }
.total-box .grand { display: flex; justify-content: space-between; font-size: 1.3rem; font-weight: 700;
                    margin-top: 8px; padding-top: 8px; border-top: 1px solid rgba(255,255,255,.25); }
</style>
""", unsafe_allow_html=True)


def kpi_row(items):
    cols = st.columns(len(items))
    for col, (label, value) in zip(cols, items):
        col.markdown(f'<div class="kpi"><div class="lbl">{label}</div><div class="val">{value}</div></div>',
                     unsafe_allow_html=True)


def steps(current):
    names = ["1 · Upload report", "2 · Payroll summary", "3 · Invoice"]
    html = "".join(
        f'<div class="step {"done" if i < current else "now" if i == current else ""}">'
        f'{"✓ " if i < current else ""}{n}</div>'
        for i, n in enumerate(names))
    st.markdown(f'<div class="steps">{html}</div>', unsafe_allow_html=True)


# =========================
# Simple Login (same as before; password can be moved to Streamlit secrets)
# =========================
def load_users():
    try:
        cfg = dict(st.secrets.get("users", {}))
    except Exception:
        cfg = {}
    if cfg:
        return {u: {"hash": sha256(str(p).encode()).hexdigest()} for u, p in cfg.items()}
    return {"admin": {"hash": sha256("admin123".encode()).hexdigest()}}

USERS = load_users()

def auth_ok(user: str, password: str) -> bool:
    rec = USERS.get(user)
    return bool(rec) and sha256(password.encode()).hexdigest() == rec["hash"]

def login_gate():
    if st.session_state.get("auth_user"):
        return
    _, mid, _ = st.columns([1, 1.2, 1])
    with mid:
        st.markdown('<div class="app-hero"><h1>🔐 Dexcom Payroll Hub</h1>'
                    '<p>Sign in to continue</p></div>', unsafe_allow_html=True)
        with st.form("login"):
            u = st.text_input("Username")
            p = st.text_input("Password", type="password")
            go = st.form_submit_button("Sign in", use_container_width=True)
        if go:
            if auth_ok(u.strip(), p):
                st.session_state["auth_user"] = u.strip()
                st.rerun()
            else:
                st.error("Invalid username or password.")
    st.stop()

login_gate()

# =========================
# Sidebar — shared settings
# =========================
with st.sidebar:
    st.caption(f"Signed in as **{st.session_state['auth_user']}**")
    st.header("🧾 Invoice Settings")
    invoice_month_base = st.text_input("Invoice Month", value=f"Month of {datetime.now().strftime('%B %Y')}")
    is_new_hire = st.checkbox("New Hire Invoice")
    mgmt_rate = st.number_input("Management Fee %", value=15.0) / 100
    sst_rate = st.number_input("SST %", value=8.0) / 100
    insurance_fee = st.number_input("Insurance Fee / Head (RM)", value=50.0)
    st.header("📄 Report Settings")
    header_row = st.number_input("Header row (0-indexed)", value=2)
    sheet_slot = st.empty()
    st.divider()
    if st.button("🚪 Log out", use_container_width=True):
        st.session_state.pop("auth_user", None)
        st.rerun()

invoice_month = f"{invoice_month_base} - NEW HIRE" if is_new_hire else invoice_month_base

st.markdown('<div class="app-hero"><h1>📊 Dexcom Payroll Hub</h1>'
            '<p>Upload the Customize Report once — get the payroll summary and the invoice in one place.</p></div>',
            unsafe_allow_html=True)


# =========================
# Shared invoice view
# =========================
def show_invoice(totals, department, key):
    insurance_qty = st.number_input("Insurance Quantity", min_value=0, step=1,
                                    value=int(totals["active_headcount"]), key=f"{key}_insqty_{department}")
    invoice_df, subtotal, sst, total = build_invoice(totals, mgmt_rate, sst_rate, insurance_fee, insurance_qty)

    st.markdown(f"**{invoice_month}** — Payroll Invoice · {department}")
    left, right = st.columns([2, 1])
    with left:
        st.dataframe(invoice_df.style.format({"U.Price": "{:,.2f}", "Amount": "{:,.2f}"}),
                     use_container_width=True, hide_index=True)
    with right:
        st.markdown(
            f'<div class="total-box">'
            f'<div class="row"><span>Sub-Total</span><span>RM {subtotal:,.2f}</span></div>'
            f'<div class="row"><span>SST ({int(sst_rate*100)}%)</span><span>RM {sst:,.2f}</span></div>'
            f'<div class="grand"><span>TOTAL</span><span>RM {total:,.2f}</span></div>'
            f'<div class="row" style="margin-top:4px;font-size:.8rem;"><span>Inclusive SST</span></div>'
            f'</div>', unsafe_allow_html=True)
        st.write("")
        st.download_button(
            "📄 Download Invoice (PDF)",
            data=export_pdf(invoice_df, invoice_month, department, subtotal, sst, total, sst_rate),
            file_name=f"Invoice_{department}_{invoice_month.replace(' ', '_')}.pdf",
            mime="application/pdf", use_container_width=True, key=f"{key}_pdf")


tab_one, tab_all, tab_saved = st.tabs(
    ["🏷️ Single Department", "🗂️ All Departments", "📁 Invoice from Saved Summary"])

# =========================
# Upload (shared by first two tabs)
# =========================
with tab_one:
    uploaded_file = st.file_uploader("Upload Customize Report (Excel)", type=["xls", "xlsx", "xlsm"], key="report")

df = None
if uploaded_file:
    file_bytes = uploaded_file.getvalue()
    engine = get_engine(uploaded_file.name)

    @st.cache_data(show_spinner=False)
    def get_sheet_names(file_bytes, engine):
        with io.BytesIO(file_bytes) as bio:
            return tuple(pd.ExcelFile(bio, engine=engine).sheet_names)

    @st.cache_data(show_spinner=False)
    def read_sheet(file_bytes, sheet_name, header_row, engine):
        from payroll_logic import normalize_columns
        with io.BytesIO(file_bytes) as bio:
            d = pd.read_excel(bio, sheet_name=sheet_name, header=header_row, engine=engine)
        d.columns = normalize_columns(d.columns)
        return d

    sheet = sheet_slot.selectbox("Sheet", get_sheet_names(file_bytes, engine))
    df = read_sheet(file_bytes, sheet, header_row, engine)
    dept_col, departments = get_departments(df)

# =========================
# TAB 1 — Single department (same flow as the two original apps)
# =========================
with tab_one:
    if df is None:
        steps(0)
        st.info("Upload the Customize Report to start.")
    else:
        selected_dept = st.selectbox("Select Department", departments)
        active_clean, abscond_clean = build_summary(df, dept_col, selected_dept)
        summary_bytes = summary_excel_bytes(active_clean, abscond_clean, selected_dept)

        # Invoice reads the exact Excel the summary step produces — same as uploading it to the old app
        try:
            totals = read_active_totals(BytesIO(summary_bytes))
        except SummaryFileError as e:
            totals = None
            totals_err = str(e)

        steps(2 if totals else 1)

        gross_total = pd.to_numeric(active_clean.get("Gross Pay", pd.Series(dtype=float)), errors="coerce").sum()
        kpi_row([("Active", len(active_clean)), ("Abscond / Resign", len(abscond_clean)),
                 ("Active Gross Pay", f"RM {gross_total:,.2f}"),
                 ("Active Net Pay", f"RM {pd.to_numeric(active_clean.get('Net Pay', pd.Series(dtype=float)), errors='coerce').sum():,.2f}")])
        st.write("")

        st.subheader("Payroll Summary")
        with st.expander(f"✅ Active Employees ({len(active_clean)})", expanded=True):
            st.dataframe(active_clean, use_container_width=True)
        with st.expander(f"🚪 Abscond / Resign ({len(abscond_clean)})", expanded=False):
            st.dataframe(abscond_clean, use_container_width=True)
        st.download_button("📥 Download Payroll Summary (Excel)", summary_bytes,
            file_name=f"{selected_dept}_Payroll_Summary.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True, key="one_xlsx")

        st.divider()
        st.subheader("Invoice")
        if totals:
            show_invoice(totals, str(selected_dept).strip().upper(), key="one")
        else:
            st.warning(f"Invoice can't be built for this department: {totals_err}")

# =========================
# TAB 2 — All departments (runs the same logic once per department)
# =========================
with tab_all:
    if df is None:
        st.info("Upload the Customize Report in the **Single Department** tab first — it's shared here.")
    else:
        st.markdown(f"**{len(departments)} departments** found in `{sheet}`. "
                    "Each one uses the same summary and invoice logic as the single-department tab, "
                    "with Insurance Quantity = active headcount.")
        if st.button("⚙️ Generate all departments", use_container_width=True):
            rows, errors = [], []
            zbuf = BytesIO()
            month_tag = invoice_month.replace(" ", "_")
            with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as zf:
                prog = st.progress(0.0)
                for i, dept in enumerate(departments):
                    try:
                        a, b = build_summary(df, dept_col, dept)
                        xbytes = summary_excel_bytes(a, b, dept)
                        zf.writestr(f"Payroll_Summaries/{dept}_Payroll_Summary.xlsx", xbytes)
                        t = read_active_totals(BytesIO(xbytes))
                        inv_df, sub, sst_amt, tot = build_invoice(t, mgmt_rate, sst_rate, insurance_fee,
                                                                  t["active_headcount"])
                        dname = str(dept).strip().upper()
                        pdf = export_pdf(inv_df, invoice_month, dname, sub, sst_amt, tot, sst_rate)
                        zf.writestr(f"Invoices/Invoice_{dname}_{month_tag}.pdf", pdf.getvalue())
                        rows.append({"Department": dept, "Active": len(a), "Abscond / Resign": len(b),
                                     "Sub-Total (RM)": sub, "SST (RM)": sst_amt, "Total (RM)": tot})
                    except Exception as e:
                        errors.append(f"{dept}: {e}")
                    prog.progress((i + 1) / len(departments))
                if rows:
                    ov = pd.DataFrame(rows)
                    obuf = BytesIO()
                    ov.to_excel(obuf, index=False, sheet_name="Overview")
                    zf.writestr(f"Overview_{month_tag}.xlsx", obuf.getvalue())
            st.session_state["all_result"] = (rows, errors, zbuf.getvalue(), month_tag)

        if "all_result" in st.session_state:
            rows, errors, zbytes, month_tag = st.session_state["all_result"]
            if rows:
                ov = pd.DataFrame(rows)
                kpi_row([("Departments", len(ov)), ("Active Headcount", int(ov["Active"].sum())),
                         ("Abscond / Resign", int(ov["Abscond / Resign"].sum())),
                         ("Grand Total (incl. SST)", f"RM {ov['Total (RM)'].sum():,.2f}")])
                st.write("")
                st.dataframe(ov.style.format({"Sub-Total (RM)": "{:,.2f}", "SST (RM)": "{:,.2f}",
                                              "Total (RM)": "{:,.2f}"}),
                             use_container_width=True, hide_index=True)
                st.download_button("📦 Download all (summaries + invoices + overview, .zip)", zbytes,
                                   file_name=f"Dexcom_Payroll_{month_tag}.zip", mime="application/zip",
                                   use_container_width=True, key="all_zip")
            for err in errors:
                st.warning(f"Skipped — {err}")

# =========================
# TAB 3 — Invoice from a saved summary file (original invoice app behaviour)
# =========================
with tab_saved:
    st.caption("For re-issuing an invoice from a Payroll Summary Excel you saved earlier.")
    saved = st.file_uploader("Upload Payroll Summary Excel (with ACTIVE / ABSCOND sections)",
                             type=["xlsx"], key="saved")
    if saved:
        try:
            totals_s = read_active_totals(saved)
            show_invoice(totals_s, department_from_filename(saved), key="saved")
        except SummaryFileError as e:
            st.error(str(e))
