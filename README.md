<div align="center">

# IPO Quality of Earnings Teardown
### Swara Baby Products · FY24–FY26

**How much of a newly listed company's profit is real, repeatable operating profit?**
A financial due diligence (FDD) style quality-of-earnings review, built only from the public prospectus (final Red Herring Prospectus, 26 Nov 2026).

[![Python tests](https://github.com/Krinzo1095/IPO-Quality-of-Earnings-tear-down/actions/workflows/tests.yml/badge.svg)](https://github.com/Krinzo1095/IPO-Quality-of-Earnings-tear-down/actions/workflows/tests.yml)
[![Deploy dashboard](https://github.com/Krinzo1095/IPO-Quality-of-Earnings-tear-down/actions/workflows/pages.yml/badge.svg)](https://github.com/Krinzo1095/IPO-Quality-of-Earnings-tear-down/actions/workflows/pages.yml)
![Python](https://img.shields.io/badge/Python-3.12-1e5b4f)
![Excel](https://img.shields.io/badge/Excel-582_live_formulas-1e5b4f)
![React](https://img.shields.io/badge/React_19-TypeScript-1e5b4f)
[![Vercel](https://img.shields.io/badge/Live-ipo--qoe.vercel.app-1e5b4f?logo=vercel)](https://ipo-qoe.vercel.app/)

**[Open the live dashboard →](https://ipo-qoe.vercel.app/)**  ·  [mirror on GitHub Pages](https://krinzo1095.github.io/IPO-Quality-of-Earnings-tear-down/)

<img src="docs/dashboard.png" alt="Dashboard: reported vs adjusted EBITDA bridge with adjustment toggles" width="900">

</div>

---

## The answer in one table

Swara Baby Products listed on NSE and BSE in December 2026. Its headline FY26 EBITDA is ₹192.8 Cr. About **75%** of it survives a quality-of-earnings review.

| FY26 | Reported | Adjusted | Change |
| :-- | --: | --: | --: |
| EBITDA | ₹192.8 Cr | **₹144.2 Cr** | −25% |
| EBITDA margin | 16.6% | **12.4%** | −4.2 pts |
| Net debt | ₹438.8 Cr | **₹535.3 Cr** | +22% |
| Net debt / EBITDA | 2.3x | **3.7x** | +1.4x |
| EV / EBITDA at ₹111 | 16.3x | **22.5x** | +38% |
| P/E at ₹111 | 33.6x | **54.2x** | +61% |

₹48.5 Cr of reported EBITDA is other income: mostly government grants (including ₹14.0 Cr booked with no cash received), rent from the parent company and interest. **Red flags firing: 11 of 14.**

The 75% is the strict (buyer's) case. A light, seller-friendly case keeps 97% (₹187.8 Cr) and a middle case that treats the PLI incentive as operating keeps 78% (₹150.6 Cr). Loose listed peers trade at a median 26.4x EV/EBITDA, but none is truly comparable.

## Key findings

| # | Finding | Evidence |
| :-: | :-- | :-- |
| 1 | **Other income is 40% of FY26 profit before tax**, and the company's EBITDA KPI includes it | Up from 14% in FY24 |
| 2 | **Government grants of ₹38.1 Cr**, of which ₹14.0 Cr was recognised although none of the ₹59.2 Cr sanction had been received | Note 55 |
| 3 | **The parent is the biggest customer.** Brainbees (FirstCry) bought 22.6% of FY26 revenue; related parties 25.7% in total. The top 3 customers are 51% | Related-party and concentration notes |
| 4 | **Profit isn't fully becoming cash.** FY26 operating cash flow was ₹74.9 Cr, 39% of reported EBITDA, after heavy grant and working-capital swings | Cash flow statement |
| 5 | **A ₹447 Cr export obligation** under the EPCG scheme, against exports of ₹17.5 Cr a year. ₹73.4 Cr of saved customs duty plus ₹26.3 Cr interest is at risk across the group | Risk factors, p57 |
| 6 | **Adjusted net debt is ₹535.3 Cr**, 3.7x adjusted EBITDA, before IPO proceeds | Net_Debt tab |
| 7 | **The draft and final prospectus disagree on cash flow.** The final one moves capital advances to investing, lifting FY26 operating cash flow from ₹18.5 Cr to ₹74.9 Cr | [`output/drhp_vs_rhp_comparison.txt`](output/drhp_vs_rhp_comparison.txt) |
| 8 | **The latest quarter looks weaker.** April to June 2026: operating margin 9.5%, and other income is 56% of profit before tax | Q1_FY27 tab |

> These are judgement calls, not accusations. Every one cites the prospectus page, and each can be switched off in the databook and on the dashboard.

**What holds up:** revenue from unrelated customers grew 22.6% in FY26, gross margin is stable at 31–34%, inventory days improved from 129 to 106, and every tie-out against the filing agrees to zero.

## What's inside

| Part | What it does | Where |
| :-- | :-- | :-- |
| 🐍 **Python extractor** | Finds the restated P&L, balance sheet and cash flow in the 510-page PDF, parses every line with its page number, runs tie-out checks, and lists what changed from the draft. `verify_notes.py` checks all 81 hand-captured figures against their cited pages | [`extractor/`](extractor) |
| 📊 **Excel QoE databook** | 18 tabs: source data, P&L summary, QoE bridge with on/off switches and three cases, working capital, net debt and debt-like items, cash conversion, valuation with peers, latest quarter, red flags, management questions, checks. 582 live formulas | [`databook/Swara_QoE_Databook.xlsx`](databook/Swara_QoE_Databook.xlsx) |
| ⚙️ **Python analytics** | Mirrors the databook, runs 14 red-flag rules and writes the data file for the dashboard | [`analytics/qoe.py`](analytics/qoe.py) |
| 🖥️ **Web dashboard** | Flip each adjustment, move the IPO price, and read every idea as a pro or as a 10-year-old | [`web/`](web) |
| ✅ **Tests** | Pin the headline numbers to the filing and the databook | [`tests/`](tests) |

## How it fits together

```mermaid
flowchart LR
    A[RHP PDF<br/>510 pages] --> B[extract_statements.py<br/>tie-out checks]
    B --> C[output/*.csv]
    N[filing_notes.py<br/>notes with page refs] --> D
    N --> E
    N --> V[verify_notes.py<br/>81 figures checked]
    C --> D[build_databook.py]
    D --> X[(Excel databook<br/>18 tabs)]
    C --> E[analytics/qoe.py<br/>14 red-flag rules]
    E --> J[swara.json]
    J --> W[React dashboard<br/>Vercel + Pages]
```

## Run it

```bash
pip install -r requirements.txt

# 1. Download the final RHP into data/swara_rhp.pdf (public):
#    https://www.kotakneo.com/uploads/swara_baby_products_limited_ipo_rhp_0330bfeef1.pdf
python extractor/extract_statements.py data/swara_rhp.pdf
python extractor/verify_notes.py data/swara_rhp.pdf

# 2. Rebuild the Excel databook and the dashboard data
python databook/build_databook.py
python analytics/qoe.py
python -m pytest -q tests

# 3. Run the dashboard
cd web && npm install && npm run dev
```

The CSVs in `output/` are committed, so steps 2 and 3 work without downloading the PDF. The earlier draft (DRHP) is [here](https://nsearchives.nseindia.com/corporate/Registration_02072026083806_DRHP.pdf); run the extractor on it with `--compare output` to see what the final version restated.

## Limitations

- **Built from public documents only.** No management access, no general ledger, no data room. A real FDD would test the adjustments against source records.
- **The adjustments are judgement calls.** That is why there are three cases and every switch can be flipped.
- **The working-capital peg is indicative.** Only three year-end balance sheets and one quarter exist, so a monthly average peg can't be built; seasonality is unknown.
- **The EPCG exposure is a ceiling.** It is duty saved that becomes payable only if the export obligation is missed by the deadline.
- **Peers are loose.** No listed Indian company makes diapers for a parent retailer, so multiples are a sense-check.
- **Note figures are hand-captured.** They are machine-checked against their cited pages, but a figure on the right page can still be the wrong line.

<details>
<summary><b>Method notes</b></summary>

- Amounts are in ₹ million in the data and databook (as filed) and in ₹ crore on the dashboard. FY26 = 1 April 2025 to 31 March 2026.
- Statements are parsed with PyMuPDF from word positions. pdfplumber splits digits in this filing ("1 1,639.00"), so its output was rejected after inspection.
- Note tables vary too much in layout to parse reliably, so note-level numbers are captured by hand in `extractor/filing_notes.py`, each with its PDF page, and `verify_notes.py` confirms each figure appears on that page.
- The prospectus states that Swara has no listed peers. The peer table is a loose sense-check of Indian personal-care names (Yahoo Finance trailing multiples, 15 Dec 2026), not a valuation.
- Tax on adjustments uses 25.168% (22% + surcharge + cess, concessional regime), from the tax note.

</details>

---

<div align="center">
<sub>An independent learning project built from public filings. Not investment advice. MIT licensed.</sub>
</div>
