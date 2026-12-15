"""
Swara Baby Products QoE: restated financial statement extractor.

What it does
------------
1. Opens the DRHP/RHP PDF.
2. Finds the page that holds each restated statement (by its title).
3. Reads each line of that page and splits it into: label, note number, and the
   period columns. The draft prospectus (DRHP) has 3 columns (FY26, FY25, FY24);
   the final Red Herring Prospectus (RHP) adds the latest quarter in front
   (Q1 FY27, three months to 30 June 2026). The column count is detected per page.
4. Saves tidy tables to CSV and one Excel file you can paste into the databook.

Run (from the project folder):
    python extractor/extract_statements.py data/swara_rhp.pdf
    python extractor/extract_statements.py data/swara_drhp.pdf --compare output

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
STUB = "Q1FY27"                    # extra first column in the RHP only
PERIODS_RHP = [STUB] + YEARS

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


def count_columns(page) -> int:
    """3 for the DRHP layout, 4 when the RHP's stub-period column is present."""
    four = sum(1 for w in page_lines(page) if len(w) >= 5 and all(NUM_RE.match(x) for x in w[-4:]))
    return 4 if four >= 5 else 3


def parse_page(page, statement: str, pdf_page_no: int) -> pd.DataFrame:
    """Keep every line that ends in one number per period."""
    n = count_columns(page)
    periods = PERIODS_RHP if n == 4 else YEARS
    rows = []
    for words in page_lines(page):
        if len(words) < n + 1 or not all(NUM_RE.match(w) for w in words[-n:]):
            continue
        label_words, values = words[:-n], words[-n:]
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
                **{p: to_number(v) for p, v in zip(periods, values)},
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
        df = normalise_labels(pd.concat(frames, ignore_index=True))
        out[key] = df
        print(f"{key:16s} pdf page {idx + 1}: {len(df)} lines")
    return out


# The RHP words some labels for a part-year ("for the period/year"); map them
# back to the DRHP wording so every check and lookup uses one name.
def normalise_labels(df: pd.DataFrame) -> pd.DataFrame:
    """'... the period/ year' and '... the period / year' -> '... the year'."""
    df = df.copy()
    df["line_item"] = df["line_item"].str.replace(r"period\s*/\s*year", "year", regex=True)
    return df


def period_cols(df: pd.DataFrame) -> list[str]:
    return [p for p in PERIODS_RHP if p in df.columns]


def get(df: pd.DataFrame, label: str) -> pd.Series:
    """Return one line's period values, matching the filed label exactly (case-insensitive)."""
    hit = df[df["line_item"].str.lower() == label.lower()]
    if hit.empty:
        raise KeyError(f"'{label}' not found in {df['statement'].iloc[0]}")
    return hit.iloc[0][period_cols(df)].astype(float)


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


def compare(tables: dict[str, pd.DataFrame], ref_dir: Path) -> bool:
    """Check that every FY24-FY26 number matches an earlier extraction (e.g. DRHP vs RHP).

    Lines are compared in order, because labels repeat (two 'Borrowings' lines,
    one current and one non-current). A restatement between the draft and the
    final prospectus shows up here line by line.
    """
    all_ok = True
    for name, df in tables.items():
        ref = pd.read_csv(ref_dir / f"{name}.csv")
        if len(ref) != len(df):
            print(f"  {name:16s} line count changed: {len(ref)} -> {len(df)}")
            all_ok = False
            continue
        changed = 0
        for (_, new), (_, old) in zip(df.iterrows(), ref.iterrows()):
            if new["line_item"].lower() != str(old["line_item"]).lower():
                print(f"     label changed: '{old['line_item']}' -> '{new['line_item']}'")
            d = {y: (old[y], new[y]) for y in YEARS if abs(new[y] - old[y]) > 0.005}
            if d:
                changed += 1
                print(f"     {new['line_item']}: " + ", ".join(f"{y} {a:,.2f} -> {b:,.2f}" for y, (a, b) in d.items()))
        print(f"  {name:16s} {len(df)} lines, {changed} changed")
        all_ok &= changed == 0
    return all_ok


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    pdf_path = Path(args[0] if args else "data/swara_rhp.pdf")
    out_dir = Path("output")

    tables = extract(pdf_path)
    print("Tie-out checks:")
    if not checks(tables):
        sys.exit("Extraction failed a tie-out check. Look at the FAIL lines above before using the output.")

    if "--compare" in sys.argv:
        print(f"Comparing FY24-FY26 with {args[1]}:")
        ok = compare(tables, Path(args[1]))
        print("  SAME NUMBERS" if ok else "  DIFFERENCES FOUND (see above)")
        return

    out_dir.mkdir(exist_ok=True)
    with pd.ExcelWriter(out_dir / "swara_statements.xlsx") as xl:
        for name, df in tables.items():
            df.to_csv(out_dir / f"{name}.csv", index=False)
            df.to_excel(xl, sheet_name=name[:31], index=False)
    print(f"Saved to {out_dir.resolve()}")


if __name__ == "__main__":
    main()
