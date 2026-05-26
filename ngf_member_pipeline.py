"""
NGF Member PDF Pipeline  v4.0
==============================
Nowabenki Gonomukhi Foundation — Monthly Member PDF Processor

WHAT CHANGED IN v4.0 (everything comes from INSIDE the PDF) ─────
  The file name no longer matters to the data. Name the files however
  you like for your own tracking (e.g. so the same report is never
  downloaded twice) — the script ignores the name and reads everything
  from inside the PDF:

    • BranchCode  → from the "Office Code : 0023" line on page 1
    • BranchName  → looked up in the FIXED branch map below (0023 → Abaderhat)
    • Month/Year  → from the PDF header (the "April-2026" line)

  The file name is recorded as-is in the savings CSV's FileName column,
  purely so you can trace each row back to its file. Nothing is parsed
  from it.

  Safety net: if a PDF is ever missing its "Office Code" line, the
  script falls back to a 4-digit code at the start of the file name.

  Duplicate guard: if two files resolve to the same Branch + Month + Year,
  the second one is skipped (and reported) so totals are never doubled.

  The three CSV outputs, their column names and their numbers are
  IDENTICAL to v2.x.  Only the BranchName values are now the clean,
  standardised names from the fixed map (e.g. Krisnanagr → Krishnanagar).

TABLE EXTRACTION LOGIC (unchanged from v2.x):
  SAMITY  → Page 1,    first table,  first 'Total' row with ≥6 numbers
  SAVINGS → Any page,  any table,    'Grand Total' row (table or plain text)
  MEMBER  → Last page, LAST  table,  last  'Total' row with ≥8 numbers

Output CSVs (column names match Power BI exactly):
  samity_dataset.csv
  savings_dataset.csv
  member_status_dataset.csv

Usage:
  Double-click run_pipeline.bat
  python ngf_member_pipeline.py
  python ngf_member_pipeline.py "C:\\pdfs" "C:\\output"
"""

import os, re, csv, sys, calendar
from datetime import date
from pathlib import Path

# ═══════════════════════════════════════════════════════════════
#  ▶  CONFIGURATION — edit these two paths before first run
# ═══════════════════════════════════════════════════════════════
PDF_FOLDER = r"G:\My Drive\NGF Monthly Meeting Report\Member NGF"
OUTPUT_FOLDER = r"C:\Users\ASUS\OneDrive\OUTPUT Folder Monthly Report"
# ═══════════════════════════════════════════════════════════════

MONTH_MAP = {m.lower(): i for i, m in enumerate(calendar.month_name) if m}

# ──────────────────────────────────────────────────────────────
#  FIXED BRANCH MAP  —  4-digit code → official branch name
#  This is the single source of truth for branch names.
#  To rename a branch or add a new one, edit only this dict.
# ──────────────────────────────────────────────────────────────
BRANCH_NAME_MAP = {
    "0001": "Nowabenki-01",
    "0002": "Kashimari",
    "0003": "Burigoalinee",
    "0004": "Shyamnagar",
    "0005": "Patakhali",
    "0006": "Vetkhali",
    "0007": "Krishnanagar",
    "0008": "Kalibari",
    "0009": "Nurnagar",
    "0010": "Nalta",
    "0011": "Anuliya",
    "0012": "Uttorbedkashi",
    "0013": "Gabura",
    "0014": "Sakhipur",
    "0015": "Ashasuni",
    "0016": "Antabuniya",
    "0017": "Dokkhin Badkashi",
    "0018": "Atulia",
    "0019": "Henchi",
    "0020": "Bohera",
    "0021": "Jaigermhal",
    "0022": "Brammarajpur",
    "0023": "Abaderhat",
    "0024": "Bangancharra",
    "0025": "Bankra",
    "0026": "Nowabenki-02",
    "0027": "Ratanpur",
    "0028": "Kaligonj",
    "0029": "Shankerkati",
    "0030": "Munshigonj",
    "0031": "Gilabari",
    "0032": "Kolaroa",
    "0033": "Satkhira Sadar",
    "0034": "Tala",
    "0035": "Kapilmoni",
    "0036": "Navaron",
    "0037": "Laxmikhali",
    "0038": "Koikhali",
    "0039": "Koyra",
    "0040": "Horinagar",
    "0041": "Pulerhat",
    "0042": "Batiaghata",
    "0043": "Dumuria",
    "0044": "Khedapara",
}

# ──────────────────────────────────────────────────────────────
#  OUTPUT COLUMN SCHEMAS (must match Power BI exactly)
# ──────────────────────────────────────────────────────────────

SAMITY_COLS = [
    "BranchName", "BranchCode", "Month", "ReportDate",
    "SamityTotal", "MemberTotal", "Year",
]

SAVINGS_COLS = [
    "FileName", "BranchCode", "BranchName", "MonthName", "Year", "MonthEndDate",
    "LastMonthSavingsBalance", "SavingsCollectionThisMonth",
    "SavingsWithdrawalThisMonth", "SavingsTransferThisMonth",
    "SavingsBalanceEndOfMonth", "TotalSavingsBalance",
]

MEMBER_COLS = [
    "BranchName", "BranchCode", "Month", "ReportDate",
    "LastMonthMembers", "DropoutThisMonth", "AdmissionThisMonth",
    "MembersEndOfMonth", "Year", "MemberTransfer",
]

# ──────────────────────────────────────────────────────────────
#  HELPERS
# ──────────────────────────────────────────────────────────────


# Pause only when run by itself (double-clicked). The run-all bat sets
# NGF_RUN_ALL=1 so the chain never stops to wait for a keypress.
def _pause_if_interactive():
    import os
    if os.environ.get('NGF_RUN_ALL') != '1':
        try:
            _pause_if_interactive()
        except EOFError:
            pass


def is_numeric(val) -> bool:
    return bool(val is not None and re.fullmatch(r"-?\d+", str(val).strip()))

def to_int(val) -> int:
    try:
        return int(str(val).strip())
    except Exception:
        return 0

# ──────────────────────────────────────────────────────────────
#  BRANCH CODE  —  from inside the PDF ('Office Code : 0023')
#  The file name is only a last-resort fallback.
# ──────────────────────────────────────────────────────────────

def code_from_pdf(pdf) -> str | None:
    """Reads 'Office Code : 0023' from page 1 → '0023' (the source of truth)."""
    text = pdf.pages[0].extract_text() or ""
    m = re.search(r'Office\s*Code\s*[:\-]?\s*(\d{1,4})', text, re.IGNORECASE)
    return m.group(1).zfill(4) if m else None

def code_from_filename(filename: str) -> str | None:
    """Leading digits of the file name → zero-padded 4-digit code.
       Used ONLY if the PDF has no 'Office Code' line.
       '0023.pdf' → '0023'   '23 April.pdf' → '0023'   'abc.pdf' → None"""
    m = re.match(r'\s*(\d{1,4})', Path(filename).stem)
    return m.group(1).zfill(4) if m else None

def resolve_branch_code(filename: str, pdf) -> str:
    code = code_from_pdf(pdf)             # everything comes from the PDF
    if code:
        return code
    # Fallback only — the PDF was missing its Office Code line
    file_code = code_from_filename(filename)
    if file_code:
        print(f"             WARN No 'Office Code' inside the PDF — "
              f"falling back to filename code {file_code}")
        return file_code
    raise ValueError(
        "No 'Office Code' line inside the PDF and no leading code on the "
        "file name."
    )

# ──────────────────────────────────────────────────────────────
#  MONTH / YEAR  —  read from the PDF header (the "April-2026" line)
# ──────────────────────────────────────────────────────────────

_MONTHS = (r'(January|February|March|April|May|June|July|August|'
           r'September|October|November|December)')
_PERIOD_RE = re.compile(_MONTHS + r'\s*[-/ ]\s*(\d{4})', re.IGNORECASE)

def extract_report_period(pdf) -> tuple[str, int]:
    """First header line that looks like 'April-2026' → ('April', 2026).
       The 'Printed Date :22-May-2026' line is skipped so it can't be
       mistaken for the report month."""
    text = pdf.pages[0].extract_text() or ""
    for line in text.splitlines():
        if not line.strip() or re.search(r'Printed', line, re.IGNORECASE):
            continue
        m = _PERIOD_RE.search(line)
        if m:
            return m.group(1).capitalize(), int(m.group(2))
    raise ValueError("Report Month-Year (e.g. 'April-2026') not found on page 1")

# ──────────────────────────────────────────────────────────────
#  TABLE 1 — SAMITY   (unchanged logic)
#  Page 1 → first table → first 'Total' row with ≥6 numbers
# ──────────────────────────────────────────────────────────────

def extract_samity(pdf) -> dict:
    tables = pdf.pages[0].extract_tables()
    if not tables:
        raise ValueError("No table on page 1 (Samity)")

    for row in tables[0]:
        if row and str(row[0] or "").strip().lower() == "total":
            nums = [v for v in row if is_numeric(v)]
            if len(nums) >= 6:
                return {
                    "SamityTotal": to_int(nums[-4]),
                    "MemberTotal": to_int(nums[-1]),
                }

    raise ValueError("Samity 'Total' row not found on page 1")

# ──────────────────────────────────────────────────────────────
#  TABLE 2 — SAVINGS   (unchanged logic)
#  Any page → 'Grand Total' → 5 numbers (table row, or plain-text fallback)
# ──────────────────────────────────────────────────────────────

def extract_savings(pdf) -> dict:
    for page in pdf.pages:
        text = page.extract_text() or ""
        if "Grand Total" not in text:
            continue

        # Strategy 1 — table row
        for table in page.extract_tables():
            for row in table:
                flat  = [v for v in row if v is not None and str(v).strip()]
                label = str(flat[0]).strip().lower() if flat else ""
                if "grand" in label and "total" in label:
                    nums = [v for v in flat[1:] if is_numeric(v)]
                    if len(nums) >= 5:
                        bal = to_int(nums[4])
                        return {
                            "LastMonthSavingsBalance":    to_int(nums[0]),
                            "SavingsCollectionThisMonth": to_int(nums[1]),
                            "SavingsTransferThisMonth":   to_int(nums[2]),
                            "SavingsWithdrawalThisMonth": to_int(nums[3]),
                            "SavingsBalanceEndOfMonth":   bal,
                            "TotalSavingsBalance":        bal,
                        }

        # Strategy 2 — plain text regex fallback
        match = re.search(
            r'Grand\s+Total[^0-9-]*(-?\d+)\s+(-?\d+)\s+(-?\d+)\s+(-?\d+)\s+(-?\d+)',
            text
        )
        if match:
            nums = [int(match.group(i)) for i in range(1, 6)]
            bal  = nums[4]
            return {
                "LastMonthSavingsBalance":    nums[0],
                "SavingsCollectionThisMonth": nums[1],
                "SavingsTransferThisMonth":   nums[2],
                "SavingsWithdrawalThisMonth": nums[3],
                "SavingsBalanceEndOfMonth":   bal,
                "TotalSavingsBalance":        bal,
            }

    raise ValueError("'Grand Total' not found in any savings page")

# ──────────────────────────────────────────────────────────────
#  TABLE 3 — MEMBER STATUS   (unchanged logic)
#  Last page → LAST table → last 'Total' row with ≥8 numbers
# ──────────────────────────────────────────────────────────────

def extract_member(pdf) -> dict:
    tables = pdf.pages[-1].extract_tables()
    if not tables:
        raise ValueError("No tables on last page (Member Status)")

    last_table = tables[-1]   # always the Member Status table

    for row in reversed(last_table):
        if row and str(row[0] or "").strip().lower() == "total":
            nums = [v for v in row if is_numeric(v)]
            if len(nums) >= 8:
                return {
                    "LastMonthMembers":   to_int(nums[0]),
                    "AdmissionThisMonth": to_int(nums[1]),
                    "MemberTransfer":     to_int(nums[2]),
                    "DropoutThisMonth":   to_int(nums[3]),
                    "MembersEndOfMonth":  to_int(nums[4]),
                }

    raise ValueError("Member 'Total' row not found in last table of last page")

# ──────────────────────────────────────────────────────────────
#  PROCESS ONE PDF
# ──────────────────────────────────────────────────────────────

def process_pdf(pdf_path: str):
    try:
        import pdfplumber
    except ImportError:
        raise ImportError("pdfplumber not installed — run: pip install pdfplumber")

    filename = os.path.basename(pdf_path)

    with pdfplumber.open(pdf_path) as pdf:
        # 1) Branch code (file name first, PDF Office Code as fallback)
        branch_code = resolve_branch_code(filename, pdf)

        # 2) Branch name from the fixed map
        branch_name = BRANCH_NAME_MAP.get(branch_code)
        if branch_name is None:
            raise ValueError(
                f"Branch code {branch_code} is not in BRANCH_NAME_MAP "
                f"(add it to the map at the top of the script)."
            )

        # 3) Month / Year from the PDF header
        month_str, year = extract_report_period(pdf)
        month_num = MONTH_MAP.get(month_str.lower())
        if not month_num:
            raise ValueError(f"Unrecognised month '{month_str}' read from PDF")

        last_day = calendar.monthrange(year, month_num)[1]
        date_str = date(year, month_num, last_day).strftime("%A, %B %d, %Y")

        # 4) The three tables (logic unchanged)
        samity_data  = extract_samity(pdf)
        savings_data = extract_savings(pdf)
        member_data  = extract_member(pdf)

    samity_row = {
        "BranchName": branch_name,
        "BranchCode": branch_code,
        "Month":      month_str,
        "ReportDate": date_str,
        "Year":       year,
        **samity_data,
    }

    savings_row = {
        "FileName":     filename,
        "BranchCode":   branch_code,
        "BranchName":   branch_name,
        "MonthName":    month_str,
        "Year":         year,
        "MonthEndDate": date_str,
        **savings_data,
    }

    member_row = {
        "BranchName": branch_name,
        "BranchCode": branch_code,
        "Month":      month_str,
        "ReportDate": date_str,
        "Year":       year,
        **member_data,
    }

    return samity_row, savings_row, member_row

# ──────────────────────────────────────────────────────────────
#  CSV OUTPUT
# ──────────────────────────────────────────────────────────────

def write_csv(filepath: str, rows: list, columns: list):
    os.makedirs(os.path.dirname(os.path.abspath(filepath)), exist_ok=True)
    with open(filepath, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=columns, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)
    print(f"  OK  {os.path.basename(filepath)}  ({len(rows)} rows)")
    print(f"       → {filepath}")

# ──────────────────────────────────────────────────────────────
#  MAIN
# ──────────────────────────────────────────────────────────────

def main():
    pdf_folder    = PDF_FOLDER
    output_folder = OUTPUT_FOLDER

    if len(sys.argv) >= 2: pdf_folder    = sys.argv[1]
    if len(sys.argv) >= 3: output_folder = sys.argv[2]

    print("=" * 60)
    print("  NGF Member PDF Pipeline  v4.0")
    print("  Nowabenki Gonomukhi Foundation")
    print("=" * 60)

    if not os.path.isdir(pdf_folder):
        print(f"\n  ERROR: PDF folder not found:")
        print(f"    {pdf_folder}")
        print("\n  Check PDF_FOLDER path at the top of this script.")
        _pause_if_interactive()
        sys.exit(1)

    # Collect every PDF in the folder (files are now named by code).
    pdf_files = sorted(
        f for f in os.listdir(pdf_folder) if f.lower().endswith(".pdf")
    )

    if not pdf_files:
        print(f"\n  No PDFs found in:\n    {pdf_folder}")
        _pause_if_interactive()
        sys.exit(0)

    print(f"\n  PDF folder   : {pdf_folder}")
    print(f"  Output folder: {output_folder}")
    print(f"  PDFs found   : {len(pdf_files)}\n")

    samity_rows, savings_rows, member_rows = [], [], []
    errors = []
    seen   = {}   # (BranchCode, Month, Year) → filename already taken

    for filename in pdf_files:
        pdf_path = os.path.join(pdf_folder, filename)
        print(f"  Processing : {filename}")
        try:
            sr, sv, mr = process_pdf(pdf_path)

            # Duplicate guard — never count the same branch+month twice
            key = (sr["BranchCode"], sr["Month"], sr["Year"])
            if key in seen:
                print(f"             WARN DUPLICATE of '{seen[key]}' "
                      f"({sr['BranchCode']} {sr['Month']} {sr['Year']}) — skipped")
                errors.append((filename,
                               f"duplicate branch+month already taken from "
                               f"'{seen[key]}'"))
                continue
            seen[key] = filename

            samity_rows.append(sr)
            savings_rows.append(sv)
            member_rows.append(mr)
            print(f"             OK  {sr['BranchCode']} {sr['BranchName']} "
                  f"{sr['Month']} {sr['Year']} | "
                  f"Members={mr['MembersEndOfMonth']:,}  "
                  f"TotalSavings={sv['TotalSavingsBalance']:,}  "
                  f"Samities={sr['SamityTotal']}")
        except Exception as exc:
            print(f"             ERR ERROR — {exc}")
            errors.append((filename, str(exc)))

    if not samity_rows:
        print("\n  No data extracted. Review errors above.")
        _pause_if_interactive()
        sys.exit(1)

    print(f"\n  Writing CSVs ...")
    print()
    write_csv(os.path.join(output_folder, "samity_dataset.csv"),
              samity_rows,  SAMITY_COLS)
    print()
    write_csv(os.path.join(output_folder, "savings_dataset.csv"),
              savings_rows, SAVINGS_COLS)
    print()
    write_csv(os.path.join(output_folder, "member_status_dataset.csv"),
              member_rows,  MEMBER_COLS)

    print()
    print("=" * 60)
    print(f"  OK  Done — {len(samity_rows)} PDFs processed successfully.")
    print("=" * 60)

    if errors:
        print(f"\n  ERR {len(errors)} PDF(s) had errors:")
        for fname, err in errors:
            print(f"\n     FILE : {fname}")
            print(f"     ERROR: {err}")

    _pause_if_interactive()

if __name__ == "__main__":
    main()
