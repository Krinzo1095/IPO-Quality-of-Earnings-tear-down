"""
Swara Baby Products QoE: restated financial statement extractor.

What it does
------------
1. Opens the DRHP/RHP PDF.
2. Finds the page that holds each restated statement (by its title).
3. Reads each line of that page and splits it into: label, note number, and the 3 year columns.
4. Saves tidy tables to CSV and one Excel file you can paste into the databook.

Run (from the project folder):
    python extractor/extract_statements.py data/swara_drhp.pdf

Detail from the notes (other income, grants, related parties, borrowings) is
captured by hand in extractor/filing_notes.py, with a page reference for every
number, because note tables vary too much in layout to parse reliably.
"""
import re
import sys
from pathlib import Path

import pandas as pd
import pymupdf  # PyMuPDF. We use it over pdfplumber because this filing's PDF
                # splits digits ("1 1,639.00") under pdfplumber. Lesson: always
                # eyeball raw extraction before trusting it.

# Each statement and the title text that marks its page in the filing.
STATEMENTS = {
    "balance_sheet": "Restated Consolidated Statement of Assets and Liabilities",
    "profit_and_loss": "Restated Consolidated Statement of Profit and Loss",
    "cash_flow": "Restated Consolidated Statement of Cash Flows",
}

YEARS = ["FY26", "FY25", "FY24"]  # column order in the filing: newest first

# A number in the filing looks like 11,639.00 or (72.44) or a lone "-" for zero.
NUM_RE = re.compile(r"^(\(?-?[\d,]+\.\d{2}\)?|-)$")
NOTE_RE = re.compile(r"^\d{1,2}[A-Z]?$")  # note numbers like 30, 35A, 5B


def to_number(text: str) -> float:
    """'(72.44)' -> -72.44, '1,220.20' -> 1220.2, '-' -> 0.0"""
    text = text.strip()
    if text == "-":
        return 0.0
    negative = text.startswith("(") and text.endswith(")")
    value = float(text.strip("()").replace(",", ""))
    return -value if negative else value


def page_lines(page, tolerance: float = 3.0) -> list[list[str]]:
    """Rebuild the page's text lines from word positions.

    Words whose vertical centres are within `tolerance` points of each other sit
    on the same printed line. (Numbers are often 1-2 points lower than their
    labels, so exact matching would split one row into two.)
    """
    words = sorted(page.get_text("words"), key=lambda w: ((w[1] + w[3]) / 2, w[0]))
    lines, current, current_y = [], [], None
    for x0, y0, x1, y1, word, *_ in words:
        y = (y0 + y1) / 2
        if current_y is not None and abs(y - current_y) > tolerance:
            lines.append([w for _, w in sorted(current)])
            current = []
        current.append((x0, word))
        current_y = y  # compare the next word with the latest one on this line
    if current:
        lines.append([w for _, w in sorted(current)])
    return lines


def find_statement_page(doc, title: str) -> int:
    """Return the 0-based index of the page whose header is the statement itself.

    The title also appears in the index and in cross-references, so we only
    accept a page where the title sits near the top AND the page has the
    'All amounts in' units line that every primary statement carries.
    """
    for i, page in enumerate(doc):
        head = " ".join(" ".join(l) for l in page_lines(page)[:8])
        if title in head and "All amounts in" in head:
            return i
    raise ValueError(f"Could not find a page titled: {title}")


def parse_page(page, statement: str, pdf_page_no: int) -> pd.DataFrame:
    """Keep every line that ends in exactly 3 numbers (one per year)."""
    rows = []
    for words in page_lines(page):
        if len(words) < 4 or not all(NUM_RE.match(w) for w in words[-3:]):
            continue
        label_words, values = words[:-3], words[-3:]
        note = ""
        if label_words and NOTE_RE.match(label_words[-1]):
            note = label_words.pop()
        label = " ".join(label_words).strip()
        if not label:
            continue
        rows.append(
            {
                "statement": statement,
                "line_item": label,
                "note": note,
                **{y: to_number(v) for y, v in zip(YEARS, values)},
                "pdf_page": pdf_page_no,  # always keep the source page: FDD rule no. 1
            }
        )
    return pd.DataFrame(rows)


def extract(pdf_path: Path) -> dict[str, pd.DataFrame]:
    out = {}
    doc = pymupdf.open(pdf_path)
    for key, title in STATEMENTS.items():
        idx = find_statement_page(doc, title)
        # A statement can run onto the next page (the cash flow does). Read the next
        # page too, unless that page starts a different statement.
        pages = [idx]
        next_head = " ".join(" ".join(l) for l in page_lines(doc[idx + 1])[:8])
        if not any(t in next_head for k, t in STATEMENTS.items() if k != key):
            pages.append(idx + 1)
        frames = [parse_page(doc[j], key, j + 1) for j in pages]
        df = pd.concat(frames, ignore_index=True)
        out[key] = df
        print(f"{key:16s} pdf page {idx + 1}: {len(df)} lines")
    return out


def get(df: pd.DataFrame, label: str) -> pd.Series:
    """Return one line's three year values, matching the filed label exactly (case-insensitive)."""
    hit = df[df["line_item"].str.lower() == label.lower()]
    if hit.empty:
        raise KeyError(f"'{label}' not found in {df['statement'].iloc[0]}")
    return hit.iloc[0][YEARS].astype(float)


def checks(tables: dict[str, pd.DataFrame]) -> bool:
    """Tie-out checks. If one fails, the extraction is wrong, not the company."""
    pl, bs, cf = tables["profit_and_loss"], tables["balance_sheet"], tables["cash_flow"]
    tests = {
        "Balance sheet: assets = equity + liabilities":
            get(bs, "Total assets") - get(bs, "Total equity & liabilities"),
        "Balance sheet: equity + liabilities add up":
            get(bs, "Total equity") + get(bs, "Total liabilities") - get(bs, "Total equity & liabilities"),
        "P&L: total income - total expenses = profit before tax":
            get(pl, "Total income") - get(pl, "Total expenses") - get(pl, "Profit before tax"),
        "P&L: profit before tax - tax = profit for the year":
            get(pl, "Profit before tax") - get(pl, "Total tax expense") - get(pl, "Profit for the year"),
        "Cash flow: closing cash = balance sheet cash":
            get(cf, "Cash and cash equivalents at the end of the year") - get(bs, "(ii) Cash and cash equivalents"),
        "Cash flow: starts from the P&L's profit before tax":
            get(cf, "Restated profit before tax") - get(pl, "Profit before tax"),
    }
    all_ok = True
    for name, diff in tests.items():
        ok = bool((diff.abs() < 0.05).all())
        all_ok &= ok
        print(f"  {'PASS' if ok else 'FAIL'}  {name}" + ("" if ok else f"  {diff.round(2).to_dict()}"))
    return all_ok


def main():
    pdf_path = Path(sys.argv[1] if len(sys.argv) > 1 else "data/swara_drhp.pdf")
    out_dir = Path("output")
    out_dir.mkdir(exist_ok=True)

    tables = extract(pdf_path)
    print("Tie-out checks:")
    if not checks(tables):
        sys.exit("Extraction failed a tie-out check. Look at the FAIL lines above before using the output.")

    with pd.ExcelWriter(out_dir / "swara_statements.xlsx") as xl:
        for name, df in tables.items():
            df.to_csv(out_dir / f"{name}.csv", index=False)
            df.to_excel(xl, sheet_name=name[:31], index=False)
    print(f"Saved to {out_dir.resolve()}")



if __name__ == "__main__":
    main()
