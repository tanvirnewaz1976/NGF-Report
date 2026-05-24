"""
NGF Income & Expense PDF Pipeline  v3.0
=========================================
Accepts any PDF whose filename fuzzy-matches:
  - income/expense variants: incexp, income, inexp, inex, inexprep etc.
  - POMIS-4 / POMIS4 variants
  - IncExpReport, InExpense, Income Expenditure etc.

Run: python ngf_income_pipeline.py <pdf_folder> <output_folder>
  or double-click run_income_pipeline.bat
"""

import os, re, csv, sys, calendar
from datetime import date
from pathlib import Path
from collections import defaultdict

# ── paths from arguments or defaults ──────────────────────────────────────────
if len(sys.argv) >= 3:
    PDF_FOLDER    = sys.argv[1]
    OUTPUT_FOLDER = sys.argv[2]
else:
    PDF_FOLDER    = r"C:\Users\ASUS\OneDrive\NGF Monthly Meeting Report\Income Expense NGF"
    OUTPUT_FOLDER = r"C:\Users\ASUS\OneDrive\Run Machine Monthlyu report\OUTPUT Folder Monthly Report"

MONTH_MAP = {m.lower(): i for i, m in enumerate(calendar.month_name) if m}

OUTPUT_COLS = [
    "BranchCode", "BranchName", "ReportMonthEnd", "Side",
    "MainAccountCode", "MainAccountName",
    "SubAccountCode", "SubAccountsName",
    "RowType", "AmountForMonth", "AmountForYear",
]

SPLIT_X   = 295
EXP_MONTH = (150, 225)
EXP_YEAR  = (228, 295)
INC_MONTH = (435, 500)
INC_YEAR  = (505, 580)

NOISE_WORDS = {
    'SL', 'Expenditure', 'Income', 'For', 'the', 'Month', 'Year',
    'Prepared', 'By', 'Checked', 'Approved', 'Print', 'Date:',
    'Page', 'of', 'Statement', 'Comprehensive', '&',
}

CODE_RE = re.compile(r'^(?:\d{1,2}\s+)?(\d{4})[,\s]+(.*)')


# ══════════════════════════════════════════════════════════════════════════════
# Fuzzy "income & expense" detector
# ══════════════════════════════════════════════════════════════════════════════

def is_income_expense_file(filename):
    """
    Returns True if filename fuzzy-matches any income/expense variant or POMIS-4.
    Handles:
      - incexp, inexp, inex, income, inexpreport, incexpense
      - Income Expenditure, Income & Expense, InExpense Report
      - POMIS4, POMIS-4, Pomis 4
    """
    name_lower = filename.lower()
    name_compressed = re.sub(r"[ _\-]", "", name_lower)

    # ── Direct income/expense variants ───────────────────────────────────────
    inc_exp_variants = [
        "incexp", "inexp", "inex", "inexprep", "incexprep",
        "incexpense", "inexpense", "inexpreport", "incexpreport",
        "incomeexpense", "incomeexpenditure", "income&expense",
        "incomeandexpense", "incomexpense", "incompexp",
        "incexp", "iexp", "incexpen"
    ]
    for v in inc_exp_variants:
        if v in name_compressed:
            return True

    # ── Token-based: contains both 'inc'/'income' AND 'exp'/'expense' ─────────
    tokens = re.split(r"[ _\-().\d]", name_lower)
    has_inc = any(t.startswith(("inc", "inco")) for t in tokens if len(t) >= 3)
    has_exp = any(t.startswith("exp") for t in tokens if len(t) >= 3)
    if has_inc and has_exp:
        return True

    # ── Single token: 'inex', 'inexp', 'iexp' ────────────────────────────────
    for token in tokens:
        if len(token) >= 4 and token.startswith("in") and "ex" in token:
            return True

    # ── POMIS-4 / POMIS4 variants ─────────────────────────────────────────────
    pomis4_variants = ["pomis4", "pomi4", "pomiss4", "pomiis4"]
    for v in pomis4_variants:
        if v in name_compressed:
            return True

    if re.search(r"pomi[s]+[\s_\-]*4", name_lower):
        return True

    return False


# ══════════════════════════════════════════════════════════════════════════════
# Helpers
# ══════════════════════════════════════════════════════════════════════════════

def to_float(t):
    try:
        return float(str(t).replace(',', ''))
    except Exception:
        return None


def in_range(x, rng):
    return rng[0] <= x <= rng[1]


def parse_filename(filename):
    stem  = Path(filename).stem
    parts = re.split(r'[\s_]+', stem)

    code_idx = next(
        (i for i, p in enumerate(parts) if re.fullmatch(r'\d{3,4}', p)), None
    )
    if code_idx is None:
        return None

    branch_code = parts[code_idx].zfill(4)
    branch_name = " ".join(parts[:code_idx])

    month_str = next((p for p in parts if p.lower() in MONTH_MAP), None)
    year_str  = next(
        (p for p in reversed(parts)
         if re.fullmatch(r'\d{4}', p) and int(p) >= 2000), None
    )

    if not month_str or not year_str:
        return None

    month_num = MONTH_MAP[month_str.lower()]
    year      = int(year_str)
    last_day  = calendar.monthrange(year, month_num)[1]
    report_month_end = date(year, month_num, last_day).strftime('%Y-%m-%d')

    return {
        'BranchCode':     branch_code,
        'BranchName':     branch_name,
        'ReportMonthEnd': report_month_end,
    }


# ══════════════════════════════════════════════════════════════════════════════
# Step 1: Extract raw lines
# ══════════════════════════════════════════════════════════════════════════════

def extract_raw_lines(pdf):
    all_exp = []
    all_inc = []

    for page_num, page in enumerate(pdf.pages):
        words = page.extract_words()
        groups = defaultdict(list)
        for w in words:
            key = round(w['top'] / 4) * 4
            groups[key].append(w)

        for top_key in sorted(groups.keys()):
            row_words = groups[top_key]
            left  = sorted([w for w in row_words if w['x0'] < SPLIT_X],  key=lambda w: w['x0'])
            right = sorted([w for w in row_words if w['x0'] >= SPLIT_X], key=lambda w: w['x0'])

            def process_side(wds, month_rng, year_rng):
                mv, yv = None, None
                parts  = []
                for w in wds:
                    t = w['text']
                    v = to_float(t)
                    if   v is not None and in_range(w['x0'], month_rng): mv = v
                    elif v is not None and in_range(w['x0'], year_rng):  yv = v
                    elif t not in NOISE_WORDS:
                        parts.append(t)
                return {
                    'text':  ' '.join(parts),
                    'month': mv,
                    'year':  yv,
                    'page':  page_num,
                    'top':   top_key,
                }

            if left:  all_exp.append(process_side(left,  EXP_MONTH, EXP_YEAR))
            if right: all_inc.append(process_side(right, INC_MONTH, INC_YEAR))

    return all_exp, all_inc


# ══════════════════════════════════════════════════════════════════════════════
# Step 2: Consolidate lines into account entries
# ══════════════════════════════════════════════════════════════════════════════

def consolidate(raw_lines, code_prefixes):
    SKIP_PATTERNS = ['GRANDTOTAL', 'SURPLUS', 'DEFICIT']
    entries = []
    current = None

    for line in raw_lines:
        text    = (line['text'] or '').strip()
        mv, yv  = line['month'], line['year']
        text_up = text.upper().replace(' ', '').replace(',', '')

        if not text and mv is None and yv is None:
            continue

        if 'SUBTOTAL' in text_up:
            if current:
                if current['month'] is None: current['month'] = mv
                if current['year']  is None: current['year']  = yv
                entries.append(current)
                current = None
            continue

        if any(x in text_up for x in SKIP_PATTERNS) or \
           (text_up.startswith('TOTAL') and 'SUBTOTAL' not in text_up):
            if current:
                entries.append(current)
                current = None
            continue

        m = CODE_RE.match(text)
        if m:
            code      = m.group(1)
            name_rest = m.group(2).strip()
            if any(code.startswith(p) for p in code_prefixes):
                if current:
                    entries.append(current)
                row_type = 'MainHeader' if code.endswith('00') else 'SubAccount'
                current  = {
                    'type':  row_type,
                    'code':  code,
                    'name':  name_rest,
                    'month': mv,
                    'year':  yv,
                }
                continue

        if current:
            if text and mv is None and yv is None:
                current['name'] = (current['name'] + ' ' + text).strip()
            elif mv is not None or yv is not None:
                if current['month'] is None: current['month'] = mv
                if current['year']  is None: current['year']  = yv
                if text:
                    current['name'] = (current['name'] + ' ' + text).strip()

    if current:
        entries.append(current)

    return entries


# ══════════════════════════════════════════════════════════════════════════════
# Step 3: Build output rows
# ══════════════════════════════════════════════════════════════════════════════

def build_output_rows(entries, side, meta):
    rows = []
    current_main_code = None
    current_main_name = None

    for entry in entries:
        if entry['type'] == 'MainHeader':
            current_main_code = entry['code']
            current_main_name = entry['code'] + ',' + entry['name']
        elif entry['type'] == 'SubAccount':
            sub_accounts_name = entry['code'] + ',' + entry['name']
            rows.append({
                'BranchCode':      meta['BranchCode'],
                'BranchName':      meta['BranchName'],
                'ReportMonthEnd':  meta['ReportMonthEnd'],
                'Side':            side,
                'MainAccountCode': current_main_code,
                'MainAccountName': current_main_name,
                'SubAccountCode':  entry['code'],
                'SubAccountsName': sub_accounts_name,
                'RowType':         'SubAccount',
                'AmountForMonth':  entry['month'] if entry['month'] is not None else 0,
                'AmountForYear':   entry['year']  if entry['year']  is not None else 0,
            })
    return rows


# ══════════════════════════════════════════════════════════════════════════════
# Process one PDF
# ══════════════════════════════════════════════════════════════════════════════

def process_pdf(pdf_path):
    try:
        import pdfplumber
    except ImportError:
        raise ImportError("pdfplumber not installed. Run: pip install pdfplumber")

    filename = os.path.basename(pdf_path)
    meta = parse_filename(filename)
    if meta is None:
        raise ValueError("Cannot read BranchCode/Month/Year from filename: " + filename)

    with pdfplumber.open(pdf_path) as pdf:
        exp_raw, inc_raw = extract_raw_lines(pdf)

    exp_entries = consolidate(exp_raw, ['5', '6', '7', '8'])
    inc_entries = consolidate(inc_raw, ['9'])
    exp_rows = build_output_rows(exp_entries, 'Expenditure', meta)
    inc_rows = build_output_rows(inc_entries, 'Income', meta)
    return exp_rows + inc_rows


# ══════════════════════════════════════════════════════════════════════════════
# CSV output
# ══════════════════════════════════════════════════════════════════════════════

def write_csv(filepath, rows, columns):
    os.makedirs(os.path.dirname(os.path.abspath(filepath)), exist_ok=True)
    with open(filepath, 'w', newline='', encoding='utf-8-sig') as f:
        writer = csv.DictWriter(f, fieldnames=columns, extrasaction='ignore')
        writer.writeheader()
        writer.writerows(rows)
    print("  OK  " + os.path.basename(filepath) + "  (" + str(len(rows)) + " rows)")
    print("      -> " + filepath)


# ══════════════════════════════════════════════════════════════════════════════
# Main
# ══════════════════════════════════════════════════════════════════════════════

def main():
    print("=" * 60)
    print("  NGF Income & Expense PDF Pipeline  v3.0")
    print("  Nowabenki Gonomukhi Foundation")
    print("=" * 60)

    if not os.path.isdir(PDF_FOLDER):
        print("\n  ERROR: PDF folder not found:\n  " + PDF_FOLDER)
        input("\nPress Enter to exit...")
        sys.exit(1)

    # ── Accept all PDFs that fuzzy-match income/expense or POMIS4 ─────────────
    all_pdfs  = sorted(f for f in os.listdir(PDF_FOLDER) if f.lower().endswith('.pdf'))
    pdf_files = [f for f in all_pdfs if is_income_expense_file(f)]
    skipped   = [f for f in all_pdfs if not is_income_expense_file(f)]

    if skipped:
        print("\n  Skipped " + str(len(skipped)) + " non-income-expense file(s):")
        for f in skipped:
            print("    - " + f)

    if not pdf_files:
        print("\n  No income/expense PDFs found in:\n  " + PDF_FOLDER)
        input("\nPress Enter to exit...")
        sys.exit(0)

    print("\n  PDF folder   : " + PDF_FOLDER)
    print("  Output folder: " + OUTPUT_FOLDER)
    print("  PDFs found   : " + str(len(pdf_files)) + "\n")

    all_rows = []
    errors   = []

    for filename in pdf_files:
        pdf_path = os.path.join(PDF_FOLDER, filename)
        print("  Processing : " + filename)
        try:
            rows = process_pdf(pdf_path)
            all_rows.extend(rows)
            exp_count = sum(1 for r in rows if r['Side'] == 'Expenditure')
            inc_count = sum(1 for r in rows if r['Side'] == 'Income')
            print("             OK  Exp=" + str(exp_count) + " rows  Inc=" + str(inc_count) + " rows")
        except Exception as exc:
            print("             ERROR: " + str(exc))
            errors.append((filename, str(exc)))

    if not all_rows:
        print("\n  No data extracted. Review errors above.")
        input("\nPress Enter to exit...")
        sys.exit(1)

    print("\n  Writing CSV...\n")
    write_csv(os.path.join(OUTPUT_FOLDER, "income_expense_dataset.csv"), all_rows, OUTPUT_COLS)

    print("\n" + "=" * 60)
    print("  DONE - " + str(len(pdf_files) - len(errors)) + " PDFs processed successfully.")
    print("=" * 60)

    if errors:
        print("\n  ERRORS in " + str(len(errors)) + " PDF(s):")
        for fname, err in errors:
            print("\n  FILE : " + fname)
            print("  ERROR: " + err)


if __name__ == "__main__":
    main()
