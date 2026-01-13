import pandas as pd
import numpy as np
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter

# =========================
# USER SETTINGS (EDIT THESE)
# =========================

ENROLLED_XLSX = r"202610 Enrolled with HEI record, No OCOG.xlsx"
ENROLLED_SHEET = None  # e.g. "Sheet1" or None for first sheet

OBR_XLSX = r"2526 OBR Roster.xlsx"
OBR_SHEET = None

BANNER_TXT = r"2526 RPT.txt"
EXCP_TXT = r"2526 EXP.txt"

OUTPUT_XLSX = r"Combined_Enrolled_OCOG.xlsx"

PARAMS = {
    "PELL_PGI_MAX": 3750,
    "ENROLLMENT_INTENSITY_CAP": 1,
    "PELL_ANNUAL_BASE": 7395,
    "PELL_HALF_YEAR_DIVISOR": 2,
    "MAX_PELL_IF_OVER_12_HRS": 3698,
    "AID_YEAR": "2025-2026",
    "TERM": "202610",
}

REPORT_TITLE = "202610 Enrolled with HEI record, No OCOG"

# Final output column order (your header row list)
OUTPUT_COLS = [
    "ID","STUDENT_NAME","PELL_PGI","TOTAL_BILLED_HOURS","TUITION_AND_FEES",
    "ENROLLMENT_INTENSITY_PCT","MAX_PELL_ELIG","OCOG_ELIGIBILITY",
    "ACADEMIC PERIOD","CAMPUS_ENROLLED","KC_BILLED","RC_BILLED",
    "TUITION SPECIFIC FUND","TS_FUND_OFFER_AMT","TS_FUND_STATUS",
    "PREVIOUSLY AWARDED?","TRANS","PROC DATE","REM SEMS","EXCP",
    "ON BANNER LIST?","VERIF_TREQ","VERIF_STATUS","UNER_TREQ","UNER_STATUS",
    "ADVSXM_TREQ","ADVSXM_STATUS","ADVSXS_TREQ","ADVSXS_STATUS",
    "ADVSXF_TREQ","ADVSXF_STATUS","OGSLSV_TREQ","OGSLSV_STATUS",
    "ZQA_INDICATOR","CERTCIT_TREQ","CERTCIT_STATUS","CERTCIT_DATE",
    "FHCERTC_TREQ","FHCERTC_STATUS","FHCERTC_DATE",
    "HSCH_TREQ","HSCH_STATUS","HSCH_DATE",
    "MESSAGE","MESSAGE_EXP_DATE",
    "SMR_BUDG_GROUP","FALL_BUDG_GROUP","SPR_BUDG_GROUP",
    "I-PROMISE","SSOWOE_OFFER_AMT",
    "SMR_SAP","FALL_SAP","SPR_SAP",
    "FGF_SMR_OFFER","FGF_FALL_OFFER","FGF_SPR_OFFER",
    "PCKG_COMP_DATE","BANNER_FISAP_INCOME","BANNER_UNMET_NEED",
    "GSNO2E_FUND","GSNO2E_OFFER_AMT","GSNO2E_STATUS",
    "GSNOCX_FUND","GSNOCX_OFFER_AMT","GSNOCX_STATUS",
    "AID_PERIOD","SMR_TMST","FAL_TMST","SPR_TMST"
]

# Rename internal column names to your final headers
RENAME_FOR_OUTPUT = {
    "SPRIDEN_ID": "ID",
    "RPRATRM_PERIOD": "ACADEMIC PERIOD",
    "TS_FUND": "TUITION SPECIFIC FUND",
}

# =========================
# HELPERS
# =========================

def read_excel(path, sheet=None):
    return pd.read_excel(path, sheet_name=sheet) if sheet else pd.read_excel(path)

def normalize_str_series(s: pd.Series) -> pd.Series:
    return s.astype(str).str.strip()

def normalize_ssn(s: pd.Series) -> pd.Series:
    return normalize_str_series(s).str.replace(r"[^0-9]", "", regex=True)

def safe_to_numeric(df, col):
    if col not in df.columns:
        raise KeyError(f"Missing expected numeric column: {col}")
    return pd.to_numeric(df[col], errors="coerce")


# =========================
# 1) READ INPUTS
# =========================

enr = read_excel(ENROLLED_XLSX, ENROLLED_SHEET)
obr = read_excel(OBR_XLSX, OBR_SHEET)

# Fixed-width text inputs (adjust widths/names later if needed)
banner = pd.read_fwf(BANNER_TXT, dtype=str, names=["ID"])
excp   = pd.read_fwf(EXCP_TXT, dtype=str, names=["ID", "EXCP"])

# =========================
# 2) NORMALIZE JOIN KEYS
# =========================

for c in ["SPBPERS_SSN", "SPRIDEN_ID"]:
    if c not in enr.columns:
        raise KeyError(f"Enrolled file missing column: {c}")
if "SSN" not in obr.columns:
    raise KeyError("OBR file missing column: SSN")
if "ID" not in banner.columns:
    raise KeyError("Banner Elig txt missing column: ID")
if "ID" not in excp.columns:
    raise KeyError("EXCP txt missing column: ID")

enr["SPBPERS_SSN"] = normalize_ssn(enr["SPBPERS_SSN"])
obr["SSN"]         = normalize_ssn(obr["SSN"])

enr["SPRIDEN_ID"]  = normalize_str_series(enr["SPRIDEN_ID"])
banner["ID"]       = normalize_str_series(banner["ID"])
excp["ID"]         = normalize_str_series(excp["ID"])

# Rename TXT IDs so they never collide with other fields
banner = banner.rename(columns={"ID": "BANNER_ID"})
excp   = excp.rename(columns={"ID": "EXCP_ID"})

# =========================
# 3) MERGES (MATCH ACCESS)
# =========================

# INNER JOIN OBR
obr_keep = ["SSN", "TRANS", "PROC DATE", "REM SEMS"]
obr_keep = [c for c in obr_keep if c in obr.columns]  # only keep what exists
df = enr.merge(obr[obr_keep], how="inner", left_on="SPBPERS_SSN", right_on="SSN")

# LEFT JOIN Banner
df = df.merge(banner, how="left", left_on="SPRIDEN_ID", right_on="BANNER_ID")

# LEFT JOIN EXCP
df = df.merge(excp, how="left", left_on="SPRIDEN_ID", right_on="EXCP_ID")

# ON BANNER LIST? flag (NO second merge)
df["ON BANNER LIST?"] = np.where(df["BANNER_ID"].notna(), "Y", "N")

# =========================
# 4) FILTER
# =========================

df["PELL_PGI"] = safe_to_numeric(df, "PELL_PGI")
df = df[df["PELL_PGI"] <= PARAMS["PELL_PGI_MAX"]].copy()

# =========================
# 5) CALCULATIONS
# =========================

df["TOTAL_BILLED_HOURS"] = safe_to_numeric(df, "TOTAL_BILLED_HOURS")
df["TUITION_AND_FEES"]   = safe_to_numeric(df, "TUITION_AND_FEES")

df["ENROLLMENT_INTENSITY_PCT"] = np.where(
    (df["TOTAL_BILLED_HOURS"] / 12) > PARAMS["ENROLLMENT_INTENSITY_CAP"],
    PARAMS["ENROLLMENT_INTENSITY_CAP"],
    (df["TOTAL_BILLED_HOURS"] / 12)
)

hours_ratio_2dp = (df["TOTAL_BILLED_HOURS"] / 12).round(2)
df["MAX_PELL_ELIG"] = np.where(
    df["TOTAL_BILLED_HOURS"] > 12,
    PARAMS["MAX_PELL_IF_OVER_12_HRS"],
    (PARAMS["PELL_ANNUAL_BASE"] * hours_ratio_2dp / PARAMS["PELL_HALF_YEAR_DIVISOR"]).round(0)
)

df["OCOG_ELIGIBILITY"] = df["TUITION_AND_FEES"] - df["MAX_PELL_ELIG"]

df["PREVIOUSLY AWARDED?"] = (
    np.where(df["OCOG_ORIG_OFFER"].notna(), "Y", "N")
    if "OCOG_ORIG_OFFER" in df.columns
    else "N"
)

# =========================
# 6) SORT
# =========================

if "STUDENT_NAME" in df.columns:
    df = df.sort_values("STUDENT_NAME", kind="mergesort")

# =========================
# 7) RENAME + SELECT OUTPUT COLUMNS
# =========================

df = df.rename(columns=RENAME_FOR_OUTPUT)

# Create any missing output columns as blanks (so selection never crashes)
for c in OUTPUT_COLS:
    if c not in df.columns:
        df[c] = ""

df_out = df[OUTPUT_COLS].copy()

# =========================
# 8) WRITE OUTPUT
# =========================

run_ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

with pd.ExcelWriter(OUTPUT_XLSX, engine="openpyxl") as writer:
    df_out.to_excel(writer, sheet_name="Report", index=False)

    doc_rows = [
        ["Report Title", REPORT_TITLE],
        ["Generated", run_ts],
        ["", ""],
        ["Input Files", ""],
        ["Enrolled (xlsx)", ENROLLED_XLSX],
        ["OBR (xlsx)", OBR_XLSX],
        ["Banner Elig (txt)", BANNER_TXT],
        ["EXCP (txt)", EXCP_TXT],
        ["", ""],
        ["Join Logic", ""],
        ["1) INNER JOIN", "Enrolled.SPBPERS_SSN = OBR.SSN"],
        ["2) LEFT JOIN", "Enrolled.SPRIDEN_ID = BannerElig.ID"],
        ["3) LEFT JOIN", "Enrolled.SPRIDEN_ID = EXCP.ID"],
        ["", ""],
        ["Filter", ""],
        ["PELL_PGI", f"<= {PARAMS['PELL_PGI_MAX']}"],
        ["", ""],
        ["Calculated Columns", ""],
        ["ENROLLMENT_INTENSITY_PCT", "min(TOTAL_BILLED_HOURS/12, 1)"],
        ["MAX_PELL_ELIG", "IF(TOTAL_BILLED_HOURS>12, 3698, ROUND((7395*ROUND(TOTAL_BILLED_HOURS/12,2))/2,0))"],
        ["OCOG_ELIGIBILITY", "TUITION_AND_FEES - MAX_PELL_ELIG"],
        ["PREVIOUSLY AWARDED?", "Y if OCOG_ORIG_OFFER is not null else N"],
        ["ON BANNER LIST?", "Y if BannerElig.ID is not null else N"],
    ]
    pd.DataFrame(doc_rows, columns=["Item", "Value"]).to_excel(
        writer, sheet_name="Documentation", index=False
    )

# =========================
# 9) ADD HEADER ROWS TO TOP OF REPORT TAB
# =========================

wb = load_workbook(OUTPUT_XLSX)
ws = wb["Report"]

HEADER_ROWS = 6
ws.insert_rows(1, amount=HEADER_ROWS)

ws["A1"] = REPORT_TITLE
ws["A1"].font = Font(bold=True, size=14)
ws["A1"].alignment = Alignment(horizontal="left")

ws["A2"] = "Run Date/Time:"
ws["A2"].font = Font(bold=True)
ws["B2"] = run_ts

param_text = "; ".join([f"{k}={v}" for k, v in PARAMS.items()])
ws["A3"] = "Parameters Used:"
ws["A3"].font = Font(bold=True)
ws["B3"] = param_text

ws["A4"] = "Calculated Columns:"
ws["A4"].font = Font(bold=True)
ws["B4"] = (
    "ENROLLMENT_INTENSITY_PCT=min(TOTAL_BILLED_HOURS/12,1); "
    "MAX_PELL_ELIG=IF(HOURS>12,3698,ROUND((7395*ROUND(HOURS/12,2))/2,0)); "
    "OCOG_ELIGIBILITY=TUITION_AND_FEES-MAX_PELL_ELIG; "
    "Flags: PREVIOUSLY AWARDED?, ON BANNER LIST?"
)

ws.merge_cells("A1:H1")
ws.freeze_panes = f"A{HEADER_ROWS + 2}"

max_col = ws.max_column
max_row = ws.max_row
header_row = HEADER_ROWS + 1
ws.auto_filter.ref = f"A{header_row}:{get_column_letter(max_col)}{max_row}"

ws.column_dimensions["A"].width = 28
ws.column_dimensions["B"].width = 110

wb.save(OUTPUT_XLSX)
print(f"Done. Wrote: {OUTPUT_XLSX}")
