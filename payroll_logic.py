"""Payroll summary logic — copied unchanged from payroll-summary-streamlit/app.py.
Only wrapped in functions so the hub can call it per department."""
import io
from io import BytesIO
import pandas as pd

def normalize_columns(cols):
    return (
        pd.Index(cols).astype(str)
        .str.replace("\u00a0", " ", regex=False)
        .str.replace(r"\s+", " ", regex=True)
        .str.strip()
    )

def first_match(name_or_patterns, columns):
    pats = name_or_patterns if isinstance(name_or_patterns, (list, tuple)) else [name_or_patterns]
    lower = {c.lower(): c for c in columns}
    for p in pats:
        p = p.lower()
        if p in lower:
            return lower[p]
        for k, orig in lower.items():
            if p in k:
                return orig
    return None

def numcol(df, name, alts=None, default=0):
    candidates = [name] + (alts or [])
    for c in candidates:
        if c in df.columns:
            return pd.to_numeric(df[c], errors="coerce").fillna(0)
    return pd.Series(default, index=df.index)

def get_engine(filename):
    """Pick the correct pandas Excel engine based on file extension.

    .xls            -> xlrd   (legacy binary Excel format)
    .xlsx / .xlsm   -> openpyxl
    """
    ext = filename.lower().rsplit(".", 1)[-1]
    if ext == "xls":
        return "xlrd"
    return "openpyxl"

FINAL_EXPORT_COLUMNS = [

    "Emp No","Name","C/Center","Join Date","Resign Date","Position","Group",

    "Monthly Salary",

    "OT 1.5 (Hour)","OT 1.5 (Amount)",
    "OT 2.0 (Hour)","OT 2.0 (Amount)",
    "P.H 2.0 (Hour)","P.H 2.0 (Amount)",
    "OT 3.0 (Hour)","OT 3.0 (Amount)",

    "Morning Shift","Night Shift",

    "Performance Incentive","Incentive Programme",
    "Recognition Award","Annual Leave",

    "Backpay","Backpay Shift Allowance","Backpay OT","Compensation (CSN)",

    "Gross Pay","EPF ER","Socso ER","EIS ER",

    "HRDF","Medical Fee",

    "Unpaid Leave","Notice in Lieu","Overpaid",

    "EPF EE","Socso EE","SKBBK","EIS EE","PCB",

    "Total Deduction","Net Pay",
]


def get_departments(df):
    """Same department detection as the original app."""
    dept_col = first_match(["C/Center","Cost Center","Department","Dept"], df.columns) or df.columns[0]
    return dept_col, sorted(df[dept_col].dropna().astype(str).unique())


def build_summary(df, dept_col, selected_dept):
    """Original lines 159-350. Returns (active_clean, abscond_clean)."""
    df_dept = df[df[dept_col].astype(str) == str(selected_dept)].copy()

    # =========================
    # Build Summary
    # =========================
    summary = df_dept.copy()

    # ---- Identity Columns ----

    join_col = first_match(["Join Date", "Joined", "Date Joined"], df_dept.columns)
    resign_col = first_match(["Resign Date", "Resign", "Termination Date"], df_dept.columns)
    pos_col = first_match(["Pos", "Position"], df_dept.columns)

    summary["Join Date"] = (
        pd.to_datetime(df_dept[join_col], errors="coerce")
        if join_col else pd.NaT
    )

    summary["Resign Date"] = (
        pd.to_datetime(df_dept[resign_col], errors="coerce")
        if resign_col else pd.NaT
    )

    summary["Position"] = (
        df_dept[pos_col].astype(str)
        if pos_col else ""
    )


    # ---- Salary / OT / Shift ----
    summary["Monthly Salary"] = numcol(df_dept, "M/Basic", ["Monthly Salary", "Basic"])

    summary["OT 1.5 (Hour)"]   = numcol(df_dept, "OT HR 1½", ["OT HR 1.5"])
    summary["OT 1.5 (Amount)"] = numcol(df_dept, "OT Amt 1½", ["OT Amt 1.5"])

    summary["OT 2.0 (Hour)"]   = numcol(df_dept, "OT HR 2")
    summary["OT 2.0 (Amount)"] = numcol(df_dept, "OT Amt 2")

    summary["P.H 2.0 (Hour)"]   = numcol(df_dept, "PH OT 2", ["PH HR 2"])
    summary["P.H 2.0 (Amount)"] = numcol(df_dept, "PH Amt 2")

    summary["OT 3.0 (Hour)"]   = numcol(df_dept, "OT HR 3")
    summary["OT 3.0 (Amount)"] = numcol(df_dept, "OT Amt 3")

    summary["Morning Shift"] = numcol(df_dept, "MS")
    summary["Night Shift"]   = numcol(df_dept, "NS")

    # ---- Incentives / Leave ----
    summary["Performance Incentive"] = numcol(df_dept, "PEI")
    summary["Incentive Programme"]   = numcol(df_dept, "ICP")
    summary["Recognition Award"]    = numcol(df_dept, "REA")
    summary["Annual Leave"]         = numcol(df_dept, "BAL")

    # ---- Backpay / CSN ----
    summary["Backpay"] = (
        numcol(df_dept, "BAC")
        + numcol(df_dept, "BBB")
        + numcol(df_dept, "BSC")
    )

    summary["Backpay Shift Allowance"] = numcol(df_dept, "BSA") + numcol(df_dept, "BMS")

    summary["Backpay OT"] = (
        numcol(df_dept, "BOT")
        + numcol(df_dept, "BO2")
        + numcol(df_dept, "BO3")
    )

    summary["Compensation (CSN)"] = numcol(df_dept, "CSN")

    # ---- Employer Statutory & HRDF ----
    summary["EPF ER"] = numcol(df_dept, "EPF ER", ["EPF`ER"])
    summary["Socso ER"] = numcol(
        df_dept,
        "Soc ER",
        [
            "SOC ER",
            "SOCSO ER",
            "Socso ER",
            "SOCSO Employer",
            "Employer Socso",
        ],
    )

    summary["EIS ER"] = numcol(df_dept, "EIS ER", ["EIS`ER"])

    summary["HRDF"] = numcol(df_dept, "HRDF")

    summary["PCB"] = numcol(
        df_dept,
        "PCB",
        ["Potongan Cukai", "Income Tax", "Tax"]
    )




    # ---- Unpaid Leave ----
    summary["Unpaid Leave"] = numcol(
        df_dept,
        "UPL",
        ["Unpaid Leave", "UPAID LEAVE", "UL"]

    )

    summary["SNT"] = numcol(df_dept,"SNT")
    summary["Notice in Lieu"] = summary["SNT"]

    summary["Overpaid"] = numcol(df_dept,"OAW")+numcol(df_dept,"OVR")+numcol(df_dept,"OVT")

    # ---- Recalculate Gross Pay (KITTING style) ----
    summary["Gross Pay"] = (
        summary["Monthly Salary"]
        + summary["OT 1.5 (Amount)"]
        + summary["OT 2.0 (Amount)"]
        + summary["P.H 2.0 (Amount)"]
        + summary["OT 3.0 (Amount)"]
        + summary["Morning Shift"]
        + summary["Night Shift"]
        + summary["Performance Incentive"]
        + summary["Incentive Programme"]
        + summary["Recognition Award"]
        + summary["Annual Leave"]
        + summary["Backpay"]
        + summary["Backpay Shift Allowance"]
        + summary["Backpay OT"]
        + summary["Compensation (CSN)"]
        - summary["Unpaid Leave"]
        - summary["SNT"]
        - summary["Overpaid"]
    ).round(2)



    summary["MEC"] = numcol(df_dept,"MEC",["Medical"])



    summary["EPF EE"] = numcol(df_dept,"EPF EE",["EPF`EE"])
    summary["Socso EE"] = numcol(
        df_dept,
        "Soc EE",
        ["SOC EE", "SOCSO EE", "SOC`EE"]
    )

    summary["EIS EE"] = numcol(df_dept,"EIS EE",["EIS`EE"])

    summary["SKBBK"] = numcol(df_dept,"SKBBK")

    summary["Total Deduction"] = (
        summary["EPF EE"]
        + summary["Socso EE"]
        + summary["EIS EE"]
        + summary ["PCB"]
        + summary["SKBBK"]
    )


    summary["Net Pay"] = (
        summary["Gross Pay"]
        - summary["Total Deduction"]
        + summary["MEC"]
    ).round(2)


    # =========================
    # Active vs Abscond
    # =========================
    summary["_Net"] = pd.to_numeric(summary["Net Pay"], errors="coerce")

    active_df = summary[summary["_Net"] >= 0]
    abscond_df = summary[summary["_Net"] < 0]

    # =========================
    # Force KITTING Export Format
    # =========================
    def build_export_block(df_block):

        df_out = df_block.copy()

        df_out.rename(columns={
            "MEC": "Medical Fee",
        }, inplace=True)

        df_out = df_out[[c for c in FINAL_EXPORT_COLUMNS if c in df_out.columns]]

        return df_out



    active_clean = build_export_block(active_df.drop(columns=["_Net"]))
    abscond_clean = build_export_block(abscond_df.drop(columns=["_Net"]))
    return active_clean, abscond_clean


def summary_excel_bytes(active_clean, abscond_clean, selected_dept):
    """Original Excel export (lines 364-382)."""
    out = BytesIO()

    with pd.ExcelWriter(out, engine="xlsxwriter") as writer:

        sheet_name = f"{selected_dept}_Summary"
        title_fmt = writer.book.add_format({"bold": True, "font_size": 12})

        row = 0

        active_clean.to_excel(writer, sheet_name=sheet_name, startrow=row+1, index=False)
        ws = writer.sheets[sheet_name]
        ws.write(row,0,"ACTIVE EMPLOYEES", title_fmt)

        row += len(active_clean) + 3

        abscond_clean.to_excel(writer, sheet_name=sheet_name, startrow=row+1, index=False)
        ws.write(row,0,"ABSCOND / RESIGN", title_fmt)

    out.seek(0)
    return out.getvalue()
