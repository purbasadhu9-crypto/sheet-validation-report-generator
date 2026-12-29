from pathlib import Path
import pandas as pd

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
REPORT_DIR = BASE_DIR / "reports"

DATA_DIR.mkdir(exist_ok=True)
REPORT_DIR.mkdir(exist_ok=True)

raw_path = DATA_DIR / "invoices_raw.xlsx"
master_path = DATA_DIR / "vendors_master.xlsx"
report_path = REPORT_DIR / "validation_report.xlsx"

# Create sample input files if they do not exist yet
if not master_path.exists():
    pd.DataFrame({
        "vendor": [
            "Acme Supplies",
            "Global Tech",
            "Apex Logistics",
            "CloudWorks",
        ]
    }).to_excel(master_path, index=False)

if not raw_path.exists():
    pd.DataFrame({
        "invoice_id": ["INV-101", "INV-102", "INV-102", "INV-103", "INV-104", "INV-105"],
        "vendor": ["Acme Supplies", "Global Tech", "Global Tech", None, "Unknown Corp", "Apex Logistics"],
        "date": ["2026-12-01", "2026-12-02", "2026-12-02", "2026-12-03", "2026-12-04", "2026-12-05"],
        "amount": [1200.0, 2500.0, 2500.0, 800.0, 1500.0, -300.0],
        "status": ["Paid", "Pending", "Pending", "Draft", "Pending", "Paid"],
    }).to_excel(raw_path, index=False)

# Load sheets
df = pd.read_excel(raw_path)
vendors = pd.read_excel(master_path)

required_cols = ["invoice_id", "vendor", "date", "amount"]
for col in required_cols:
    if col not in df.columns:
        raise ValueError(f"Missing required column in invoices_raw.xlsx: {col}")

if "vendor" not in vendors.columns:
    raise ValueError("Missing required column in vendors_master.xlsx: vendor")

valid_vendors = set(
    vendors["vendor"].dropna().astype(str).str.strip().str.lower()
)

# Normalize for checks
inv_norm = df["invoice_id"].fillna("").astype(str).str.strip()
vendor_norm = df["vendor"].fillna("").astype(str).str.strip().str.lower()
amount_num = pd.to_numeric(df["amount"], errors="coerce")

# Validation rules
is_duplicate = (inv_norm != "") & inv_norm.duplicated(keep=False)
has_missing = df[required_cols].isna().any(axis=1) | (inv_norm == "") | (vendor_norm == "")
unknown_vendor = (vendor_norm != "") & (~vendor_norm.isin(valid_vendors))
invalid_amount = amount_num.isna() | (amount_num <= 0)

def collect_issues(i: int) -> str:
    issues = []
    if is_duplicate.iloc[i]:
        issues.append("DUPLICATE_INVOICE")
    if has_missing.iloc[i]:
        issues.append("MISSING_VALUE")
    if unknown_vendor.iloc[i]:
        issues.append("UNKNOWN_VENDOR")
    if invalid_amount.iloc[i]:
        issues.append("INVALID_AMOUNT")
    return ", ".join(issues) if issues else "OK"

df["vendor_matched"] = vendor_norm.isin(valid_vendors).map({True: "YES", False: "NO"})
df["validation_status"] = [collect_issues(i) for i in range(len(df))]
df["needs_review"] = df["validation_status"].ne("OK")

summary = pd.DataFrame({
    "metric": [
        "total_rows",
        "ok_rows",
        "flagged_rows",
        "duplicate_invoices",
        "missing_values",
        "unknown_vendors",
        "invalid_amounts",
    ],
    "count": [
        len(df),
        int((~df["needs_review"]).sum()),
        int(df["needs_review"].sum()),
        int(is_duplicate.sum()),
        int(has_missing.sum()),
        int(unknown_vendor.sum()),
        int(invalid_amount.sum()),
    ],
})

with pd.ExcelWriter(report_path, engine="openpyxl") as writer:
    summary.to_excel(writer, sheet_name="Summary", index=False)
    df[df["needs_review"]].to_excel(writer, sheet_name="Issues_Only", index=False)
    df.to_excel(writer, sheet_name="All_Rows", index=False)

print(f"Report generated: {report_path}")