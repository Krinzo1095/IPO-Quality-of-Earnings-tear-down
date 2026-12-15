# IPO Quality of Earnings Teardown: Swara Baby Products

A financial due diligence (FDD) style quality-of-earnings review of the **Swara Baby Products** IPO (listed on NSE and BSE in December 2026), built only from the company's public Draft Red Herring Prospectus.

**The question:** how much of Swara's reported profit is real, repeatable operating profit?

**The answer (base case):** about **75%**. Reported FY26 EBITDA is ₹192.8 Cr, but ₹48.5 Cr of it is other income: mostly government grants (including ₹14.0 Cr booked with no cash received), rent from the parent company and interest. Adjusted EBITDA is **₹144.2 Cr**, a 12.4% margin against 16.6% reported. At the ₹111 IPO price, that moves EV/EBITDA from **16.3x to 22.2x** and P/E from **33.6x to 54.2x**.

| Part | What it does | Where |
| --- | --- | --- |
| Python extractor | Finds the restated P&L, balance sheet and cash flow in the 534-page PDF, parses every line with its page number, and runs tie-out checks | `extractor/` |
| Excel QoE databook | Source tabs, P&L summary, QoE bridge with switches, working capital, net debt and debt-like items, cash conversion, valuation, red flags, management questions, checks. 518 live formulas | `databook/Swara_QoE_Databook.xlsx` |
| Python analytics | Mirrors the databook, runs 14 red-flag rules and writes the data file for the dashboard | `analytics/qoe.py` |
| Web dashboard | Interactive page: flip each adjustment, move the IPO price, read every idea as a pro or as a 10-year-old | `web/` |
| Tests | Pin the headline numbers to the filing and the databook | `tests/` |

## Key findings

1. **Other income is 40% of FY26 profit before tax.** The company's EBITDA KPI includes it.
2. **Government grants of ₹38.1 Cr**, of which ₹14.0 Cr was recognised although none of the ₹59.2 Cr sanction had been received (Note 55).
3. **The parent is the biggest customer.** Brainbees (FirstCry) bought 22.6% of FY26 revenue. Related parties bought 25.7% in total.
4. **Profit isn't becoming cash.** FY26 operating cash flow was ₹18.5 Cr, 10% of reported EBITDA.
5. **A ₹447 Cr export obligation** under the EPCG scheme, against exports of ₹17.5 Cr a year. ₹24.0 Cr of saved customs duty is at risk.
6. **Adjusted net debt is ₹485.8 Cr**, 3.4x adjusted EBITDA, before IPO proceeds.

These are judgement calls, not accusations. Every one cites the DRHP page, and each can be switched off in the databook and on the dashboard.

## How it fits together

```
DRHP PDF ──► extractor/extract_statements.py ──► output/*.csv ──┬─► databook/build_databook.py ──► Swara_QoE_Databook.xlsx
                 (tie-out checks)                               │
extractor/filing_notes.py (notes, hand-captured with pages) ────┴─► analytics/qoe.py ──► web/public/data/swara.json ──► web dashboard
```

## Run it

```bash
pip install -r requirements.txt

# 1. Download the DRHP into data/ (13 MB, public):
#    https://nsearchives.nseindia.com/corporate/Registration_02072026083806_DRHP.pdf
python extractor/extract_statements.py data/swara_drhp.pdf

# 2. Rebuild the Excel databook and the dashboard data
python databook/build_databook.py
python analytics/qoe.py
python -m pytest -q tests

# 3. Run the dashboard
cd web && npm install && npm run dev
```

The CSVs in `output/` are committed, so steps 2 and 3 work without downloading the PDF.

## Method notes

- Amounts are in ₹ million in the data and databook (as filed) and in ₹ crore on the dashboard. FY26 = 1 April 2025 to 31 March 2026.
- Statements are parsed with PyMuPDF from word positions. pdfplumber splits digits in this filing ("1 1,639.00"), so its output was rejected after inspection.
- Note tables vary too much in layout to parse reliably, so note-level numbers are captured by hand in `extractor/filing_notes.py`, each with its note and PDF page.
- The DRHP states that Swara has no listed peers, so the databook leaves a peer table for the user to fill in rather than inventing comparables.

*An independent learning project, not investment advice.*
