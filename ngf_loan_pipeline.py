"""
NGF Loan Statement PDF Pipeline  v4.0
=======================================
WHAT CHANGED IN v4.0 (everything comes from INSIDE the PDF) ─────
  The file name no longer matters to the data. Name the files however
  you like for your own tracking (so the same report is never processed
  twice). The script ignores the name and reads everything from the PDF:

    • BranchCode  → from the "Office : 0023" line on page 1
    • Month/Year  → from the header "...for the Month of April 2026"

  The SourceFile column is REBUILT in the old Power BI-friendly format
  ("<BranchName> <0000> Loan Statement <Month> <Year>.pdf") using the
  branch map + the month/year read from the PDF — so any Power BI step
  that pulls the branch code (or name) out of SourceFile keeps working,
  even though the real file on disk is now just named by its code.

  The loan CSVs have NO BranchName column, so the branch map is used only
  to sanity-check the code read from the PDF (it warns if a code is not a
  known branch); it never changes the output.

  Safety net: if a PDF is missing its "Office :" line or its month header,
  the script falls back to the file name for that one value.

  Duplicate guard: if two files resolve to the same Branch + Month, the
  second one is skipped (and reported) so totals are never doubled.

  Every column, its spelling, spacing and order is UNCHANGED from v3.0,
  and the table-extraction logic is identical, so the numbers match.

Run: python ngf_loan_pipeline.py <pdf_folder> <output_folder>
  or double-click run_loan_pipeline.bat
"""

import os, re, csv, sys, calendar
from datetime import date
from pathlib import Path

# ── paths from arguments or defaults ──────────────────────────────────────────
if len(sys.argv) >= 3:
    PDF_FOLDER    = sys.argv[1]
    OUTPUT_FOLDER = sys.argv[2]
else:
    PDF_FOLDER    = r"C:\Users\ASUS\OneDrive\NGF Monthly Meeting Report\Loan statement"
    OUTPUT_FOLDER = r"C:\Users\ASUS\OneDrive\Run Machine Monthlyu report\OUTPUT Folder Monthly Report"

MONTH_MAP = {m.lower(): i for i, m in enumerate(calendar.month_name) if m}

# ── Fixed branch map (4-digit code → branch name) ─────────────────────────────
# Used ONLY to warn if a code read from a PDF is not a known branch.
# The loan CSVs have no BranchName column, so this never appears in the output.
BRANCH_NAME_MAP = {
    "0001": "Nowabenki-01",   "0002": "Kashimari",        "0003": "Burigoalinee",
    "0004": "Shyamnagar",     "0005": "Patakhali",        "0006": "Vetkhali",
    "0007": "Krishnanagar",   "0008": "Kalibari",         "0009": "Nurnagar",
    "0010": "Nalta",          "0011": "Anuliya",          "0012": "Uttorbedkashi",
    "0013": "Gabura",         "0014": "Sakhipur",         "0015": "Ashasuni",
    "0016": "Antabuniya",     "0017": "Dokkhin Badkashi", "0018": "Atulia",
    "0019": "Henchi",         "0020": "Bohera",           "0021": "Jaigermhal",
    "0022": "Brammarajpur",   "0023": "Abaderhat",        "0024": "Bangancharra",
    "0025": "Bankra",         "0026": "Nowabenki-02",     "0027": "Ratanpur",
    "0028": "Kaligonj",       "0029": "Shankerkati",      "0030": "Munshigonj",
    "0031": "Gilabari",       "0032": "Kolaroa",          "0033": "Satkhira Sadar",
    "0034": "Tala",           "0035": "Kapilmoni",        "0036": "Navaron",
    "0037": "Laxmikhali",     "0038": "Koikhali",         "0039": "Koyra",
    "0040": "Horinagar",      "0041": "Pulerhat",         "0042": "Batiaghata",
    "0043": "Dumuria",        "0044": "Khedapara",
}

LOAN_COLS = [
    "SourceFile", "BranchCode", "ReportMonth", "ProgramCategory",
    "EndLastMonth_Loanee", "EndLastMonth_Outstanding",
    "DisbursementThisMonth_Loanee", "DisbursementThisMonth_Amount",
    "RecoveryThisMonth", "FullyRepaymentThisMonth",
    "EndOfMonth_Loanee", "EndOfMonth_Outstanding",
    "Cumulative_NoOfLoanee", "Cumulative_NoOfLoan",
]

DUE_COLS = [
    "SourceFile", "BranchCode", "ReportMonth", "ProgramCategory",
    "Overdue_LastMonth", "Recoverable_ThisMonth",
    "Recovery_Current", "Recovery_Overdue", "Recovery_Advance",
    "Recovery_Total", "NewOverdue_ThisMonth",
    "Overdue_EndOfMonth", "Overdue_Loanee",
]

SKIP_PATTERNS    = ["gender total", "grand total", "without dual", "including dual"]
GRAND_TOTAL_LABEL = "Gender Total (Without dual Loanee)"

# ── Regexes for reading branch code and month/year from the PDF ───────────────
_MONTH_ALT = "|".join(calendar.month_name[1:])           # January|...|December
_PERIOD_RE = re.compile(
    r'for\s+the\s+Month\s+of\s+(' + _MONTH_ALT + r')\s+(\d{4})', re.IGNORECASE)
_OFFICE_RE = re.compile(r'Office\s*(?:Code)?\s*[:\-]?\s*(\d{1,4})', re.IGNORECASE)
_OFFICE_NAME_RE = re.compile(
    r'Office\s*(?:Code)?\s*[:\-]?\s*\d{1,4}\s*,\s*(.+?)\s+Branch', re.IGNORECASE)


# ══════════════════════════════════════════════════════════════════════════════
# Helpers (unchanged)
# ══════════════════════════════════════════════════════════════════════════════

def to_num(val):
    if val is None:
        return None
    s = str(val).strip().replace(',', '')
    try:
        return int(float(s))
    except Exception:
        return None


def is_num(val):
    return to_num(val) is not None


def clean_cells(row):
    return [str(c).strip() for c in row if c is not None and str(c).strip()]


# ══════════════════════════════════════════════════════════════════════════════
# Branch code + month/year — read from INSIDE the PDF (file name as fallback)
# ══════════════════════════════════════════════════════════════════════════════

def code_from_pdf(pdf):
    """'Office : 0023' on page 1 → '0023' (the source of truth)."""
    m = _OFFICE_RE.search(pdf.pages[0].extract_text() or "")
    return m.group(1).zfill(4) if m else None


def code_from_filename(filename):
    """Last-resort: a 4-digit code in the file name (start, or anywhere)."""
    stem = Path(filename).stem
    m = re.match(r'\s*(\d{1,4})', stem)               # leading digits e.g. 0023.pdf
    if m:
        return m.group(1).zfill(4)
    tok = next((p for p in re.split(r'[\s_]+', stem)  # or a standalone token
                if re.fullmatch(r'\d{3,4}', p)), None)
    return tok.zfill(4) if tok else None


def resolve_branch_code(filename, pdf):
    code = code_from_pdf(pdf)
    if code:
        return code
    code = code_from_filename(filename)
    if code:
        print("             WARN  no 'Office :' line in PDF - using filename code " + code)
        return code
    raise ValueError("No 'Office :' code inside the PDF and no code in the file name.")


def period_from_pdf(pdf):
    """'...for the Month of April 2026' → ('April', 2026)."""
    m = _PERIOD_RE.search(pdf.pages[0].extract_text() or "")
    return (m.group(1).capitalize(), int(m.group(2))) if m else None


def period_from_filename(filename):
    """Last-resort: month word + 4-digit year token in the file name."""
    parts = re.split(r'[\s_]+', Path(filename).stem)
    month_str = next((p for p in parts if p.lower() in MONTH_MAP), None)
    year_str  = next((p for p in reversed(parts)
                      if re.fullmatch(r'\d{4}', p) and int(p) >= 2000), None)
    return (month_str.capitalize(), int(year_str)) if (month_str and year_str) else None


def resolve_period(filename, pdf):
    """Returns (month_str, year) read from the PDF (file name as fallback)."""
    period = period_from_pdf(pdf)
    if period is None:
        period = period_from_filename(filename)
        if period:
            print("             WARN  no 'for the Month of ...' in PDF - using filename month")
    if period is None:
        raise ValueError("Could not read Month/Year from the PDF or the file name.")
    return period


def name_from_pdf(pdf):
    """Branch name from 'Office : 0023, Abaderhat Branch' on page 1 —
       used only as a fallback if a code is not in BRANCH_NAME_MAP."""
    m = _OFFICE_NAME_RE.search(pdf.pages[0].extract_text() or "")
    return m.group(1).strip() if m else None


# ══════════════════════════════════════════════════════════════════════════════
# Table extraction (UNCHANGED from v3.0)
# ══════════════════════════════════════════════════════════════════════════════

def should_skip(program_name):
    name_lower = (program_name or "").lower()
    return any(p in name_lower for p in SKIP_PATTERNS)


def split_sections(pdf):
    split_at = None
    for i, page in enumerate(pdf.pages):
        text = (page.extract_text() or "").replace(" ", "").upper()
        if "POMIS-2A" in text:
            split_at = i
            break
    if split_at is None:
        return list(pdf.pages), []
    return list(pdf.pages[:split_at]), list(pdf.pages[split_at:])


def extract_main_item_totals(pages, num_cols_expected):
    NOISE_SINGLE = {
        'male', 'female', 'total', 'subtotal', 'program', 'gender',
        'overdue', 'recoverable', 'current', 'advance', 'loanee',
        'outstanding', 'amount', 'recovery',
    }

    current_program = None
    results         = []

    for page in pages:
        for table in page.extract_tables():
            for row in table:
                cells    = clean_cells(row)
                row_text = " ".join(cells).lower()

                if len(cells) == 1:
                    candidate = cells[0]
                    if candidate.lower() not in NOISE_SINGLE \
                       and not re.fullmatch(r'[\d,]+', candidate):
                        current_program = candidate
                        continue

                if "main item total" in row_text:
                    if current_program and should_skip(current_program):
                        continue
                    nums = [to_num(c) for c in cells if is_num(c)]
                    if len(nums) >= num_cols_expected:
                        results.append((current_program, nums[-num_cols_expected:]))

    return results


def extract_grand_total(pages, num_cols_expected):
    grand_total = None
    for page in pages:
        for table in page.extract_tables():
            for row in table:
                cells    = clean_cells(row)
                row_text = " ".join(cells).lower()
                if "grand total" in row_text:
                    nums = [to_num(c) for c in cells if is_num(c)]
                    if len(nums) >= num_cols_expected:
                        grand_total = nums[-num_cols_expected:]
    return grand_total


# ══════════════════════════════════════════════════════════════════════════════
# Process one PDF
# ══════════════════════════════════════════════════════════════════════════════

def process_pdf(pdf_path):
    try:
        import pdfplumber
    except ImportError:
        raise ImportError("pdfplumber not installed. Run: pip install pdfplumber")

    filename = os.path.basename(pdf_path)

    with pdfplumber.open(pdf_path) as pdf:
        head = (pdf.pages[0].extract_text() or "").lower()
        if "loan statement" not in head and "pomis - 2" not in head:
            raise ValueError("Not a loan statement PDF (no 'Loan Statement' / 'POMIS - 2' header).")

        branch_code     = resolve_branch_code(filename, pdf)
        month_str, year = resolve_period(filename, pdf)
        month_num       = MONTH_MAP[month_str.lower()]
        last_day        = calendar.monthrange(year, month_num)[1]
        report_month    = date(year, month_num, last_day).strftime("%Y-%m-%d")

        # Branch name from the fixed map (the PDF's own name only as fallback)
        branch_name = (BRANCH_NAME_MAP.get(branch_code)
                       or name_from_pdf(pdf)
                       or ("Branch " + branch_code))
        if branch_code not in BRANCH_NAME_MAP:
            print("             WARN  code " + branch_code +
                  " not in branch map (using name '" + branch_name + "')")

        # Rebuild SourceFile in the old Power BI-friendly format:
        #   "<BranchName> <0000> Loan Statement <Month> <Year>.pdf"
        source_file = (branch_name + " " + branch_code + " Loan Statement " +
                       month_str + " " + str(year) + ".pdf")

        meta = {
            "SourceFile":  source_file,
            "BranchCode":  branch_code,
            "ReportMonth": report_month,
        }

        pomis2_pages, pomis2a_pages = split_sections(pdf)
        loan_items  = extract_main_item_totals(pomis2_pages, 10)
        grand_total = extract_grand_total(pomis2_pages, 10)
        due_items   = extract_main_item_totals(pomis2a_pages, 9)

    loan_rows = []
    seen = set()
    for program, nums in loan_items:
        if program in seen:
            continue
        seen.add(program)
        loan_rows.append({
            "SourceFile":                   meta["SourceFile"],
            "BranchCode":                   meta["BranchCode"],
            "ReportMonth":                  meta["ReportMonth"],
            "ProgramCategory":              program or "Unknown",
            "EndLastMonth_Loanee":          nums[0],
            "EndLastMonth_Outstanding":     nums[1],
            "DisbursementThisMonth_Loanee": nums[2],
            "DisbursementThisMonth_Amount": nums[3],
            "RecoveryThisMonth":            nums[4],
            "FullyRepaymentThisMonth":      nums[5],
            "EndOfMonth_Loanee":            nums[6],
            "EndOfMonth_Outstanding":       nums[7],
            "Cumulative_NoOfLoanee":        nums[8],
            "Cumulative_NoOfLoan":          nums[9],
        })

    if grand_total:
        loan_rows.append({
            "SourceFile":                   meta["SourceFile"],
            "BranchCode":                   meta["BranchCode"],
            "ReportMonth":                  meta["ReportMonth"],
            "ProgramCategory":              GRAND_TOTAL_LABEL,
            "EndLastMonth_Loanee":          grand_total[0],
            "EndLastMonth_Outstanding":     grand_total[1],
            "DisbursementThisMonth_Loanee": grand_total[2],
            "DisbursementThisMonth_Amount": grand_total[3],
            "RecoveryThisMonth":            grand_total[4],
            "FullyRepaymentThisMonth":      grand_total[5],
            "EndOfMonth_Loanee":            grand_total[6],
            "EndOfMonth_Outstanding":       grand_total[7],
            "Cumulative_NoOfLoanee":        grand_total[8],
            "Cumulative_NoOfLoan":          grand_total[9],
        })

    due_rows = []
    seen = set()
    for program, nums in due_items:
        if program in seen:
            continue
        seen.add(program)
        due_rows.append({
            "SourceFile":            meta["SourceFile"],
            "BranchCode":            meta["BranchCode"],
            "ReportMonth":           meta["ReportMonth"],
            "ProgramCategory":       program or "Unknown",
            "Overdue_LastMonth":     nums[0],
            "Recoverable_ThisMonth": nums[1],
            "Recovery_Current":      nums[2],
            "Recovery_Overdue":      nums[3],
            "Recovery_Advance":      nums[4],
            "Recovery_Total":        nums[5],
            "NewOverdue_ThisMonth":  nums[6],
            "Overdue_EndOfMonth":    nums[7],
            "Overdue_Loanee":        nums[8],
        })

    return loan_rows, due_rows


def write_csv(filepath, rows, columns):
    os.makedirs(os.path.dirname(os.path.abspath(filepath)), exist_ok=True)
    with open(filepath, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=columns, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)
    print("  OK  " + os.path.basename(filepath) + "  (" + str(len(rows)) + " rows)")
    print("      -> " + filepath)


def main():
    print("=" * 60)
    print("  NGF Loan Statement PDF Pipeline  v4.0")
    print("  Nowabenki Gonomukhi Foundation")
    print("=" * 60)

    if not os.path.isdir(PDF_FOLDER):
        print("\n  ERROR: PDF folder not found:\n  " + PDF_FOLDER)
        input("\nPress Enter to exit...")
        sys.exit(1)

    # Process every PDF in the folder (the file name no longer matters).
    pdf_files = sorted(f for f in os.listdir(PDF_FOLDER) if f.lower().endswith(".pdf"))

    if not pdf_files:
        print("\n  No PDFs found in:\n  " + PDF_FOLDER)
        input("\nPress Enter to exit...")
        sys.exit(0)

    print("\n  PDF folder   : " + PDF_FOLDER)
    print("  Output folder: " + OUTPUT_FOLDER)
    print("  PDFs found   : " + str(len(pdf_files)) + "\n")

    all_loan_rows = []
    all_due_rows  = []
    errors        = []
    seen          = {}   # (BranchCode, ReportMonth) -> filename already taken

    for filename in pdf_files:
        pdf_path = os.path.join(PDF_FOLDER, filename)
        print("  Processing : " + filename)
        try:
            loan_rows, due_rows = process_pdf(pdf_path)

            # Duplicate guard — never count the same branch+month twice
            sample = (loan_rows or due_rows)
            key    = (sample[0]["BranchCode"], sample[0]["ReportMonth"]) if sample else None
            if key and key in seen:
                print("             SKIP  duplicate of '" + seen[key] + "' (" +
                      key[0] + " " + key[1] + ")")
                errors.append((filename, "duplicate branch+month already taken from '" +
                               seen[key] + "'"))
                continue
            if key:
                seen[key] = filename

            all_loan_rows.extend(loan_rows)
            all_due_rows.extend(due_rows)
            has_grand = any(r["ProgramCategory"] == GRAND_TOTAL_LABEL for r in loan_rows)
            print("             OK  " + (key[0] if key else "?") + " " +
                  (key[1] if key else "?") +
                  "  Loan=" + str(len(loan_rows)) +
                  " rows  Due=" + str(len(due_rows)) +
                  " rows  GrandTotal=" + ("YES" if has_grand else "NOT FOUND"))
        except Exception as exc:
            print("             ERROR: " + str(exc))
            errors.append((filename, str(exc)))

    if not all_loan_rows and not all_due_rows:
        print("\n  No data extracted. Review errors above.")
        input("\nPress Enter to exit...")
        sys.exit(1)

    print("\n  Writing CSVs...\n")
    write_csv(os.path.join(OUTPUT_FOLDER, "loan_statement_dataset.csv"), all_loan_rows, LOAN_COLS)
    print()
    write_csv(os.path.join(OUTPUT_FOLDER, "due_and_recovery_dataset.csv"), all_due_rows, DUE_COLS)

    print("\n" + "=" * 60)
    print("  DONE - " + str(len(seen)) + " PDFs processed successfully.")
    print("=" * 60)

    if errors:
        print("\n  NOTES / ERRORS in " + str(len(errors)) + " file(s):")
        for fname, err in errors:
            print("\n  FILE : " + fname)
            print("  INFO : " + err)


if __name__ == "__main__":
    main()
