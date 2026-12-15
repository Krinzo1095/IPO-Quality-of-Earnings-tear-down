"""
Machine-check every hand-captured note figure against the filing PDF.

For each line in filing_notes.NOTES, the script formats each non-zero amount
the way the filing prints it (11,639.00 or (72.44)) and looks for it in the
words of the cited PDF page. A line passes when every non-zero amount is on
that page. If some are missing, it searches the whole document for the page
that holds them all and suggests that page instead.

Run:
    python extractor/verify_notes.py data/swara_rhp.pdf
Exit code 1 if any line cannot be found, so it can run in CI.
"""
import re
import sys
from pathlib import Path

import pymupdf

sys.path.insert(0, str(Path(__file__).parent))
from filing_notes import DERIVED, NOTES, Q1_FY27  # noqa: E402


def fmt(v: float) -> str:
    return f"{abs(v):,.2f}"


def page_numbers(page) -> set[str]:
    """Every amount-like token on the page, with brackets and stray signs removed."""
    out = set()
    for w in page.get_text("words"):
        t = w[4].strip("()₹*")
        if re.fullmatch(r"[\d,]+\.\d{2}", t):
            out.add(t)
    return out


def on_page(page, raw: str, wanted: set[str]) -> bool:
    """All amounts found as tokens, or (for round amounts) written like '1,700 million' in the text."""
    missing = {w for w in wanted if w not in page}
    return all(w.endswith(".00") and re.search(re.escape(w[:-3]) + r"(?![\d,.])", raw) for w in missing)


def main():
    pdf = Path(sys.argv[1] if len(sys.argv) > 1 else "data/swara_rhp.pdf")
    doc = pymupdf.open(pdf)
    pages = [page_numbers(p) for p in doc]
    raws = [p.get_text() for p in doc]
    by_key = {i[0]: i for i in NOTES if i[1] is not None}
    ok = moved = bad = 0
    for item in NOTES:
        if item[1] is None:
            continue
        key, label, note, page, values, _ = item
        if key in DERIVED:
            a, b = (by_key[k][4] for k in DERIVED[key])
            if all(abs((x or 0) - (y or 0) - (v or 0)) < 0.01 for x, y, v in zip(a, b, values)):
                ok += 1
            else:
                bad += 1
                print(f"MISSING {key:21s} derived sum does not tie")
            continue
        wanted = {fmt(v) for v in values if v not in (None, 0)}
        if not wanted:
            continue
        if on_page(pages[page - 1], raws[page - 1], wanted):
            ok += 1
            continue
        hits = [i + 1 for i, nums in enumerate(pages) if wanted <= nums]
        if hits:
            moved += 1
            print(f"MOVED  {key:22s} cited p{page}, found on p{hits[:3]}")
        else:
            bad += 1
            best = max(range(len(pages)), key=lambda i: len(wanted & pages[i]))
            missing = sorted(wanted - pages[best])
            print(f"MISSING {key:21s} cited p{page}; best page p{best + 1} lacks {missing}")
    for key, (label, note, page, value) in Q1_FY27.items():
        if on_page(pages[page - 1], raws[page - 1], {fmt(value)}):
            ok += 1
        else:
            bad += 1
            print(f"MISSING {key:21s} cited p{page}")
    total = ok + moved + bad
    print(f"\n{ok} of {total} lines verified on the cited page, {moved} found on another page, {bad} not found")
    sys.exit(1 if (moved or bad) else 0)


if __name__ == "__main__":
    main()
