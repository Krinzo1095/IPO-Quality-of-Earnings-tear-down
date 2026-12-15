"""
Builds Swara_QoE_Databook.xlsx: the Excel quality-of-earnings databook.

Run from the swara-qoe folder after the extractor:
    python extractor/extract_statements.py data/swara_drhp.pdf
    python databook/build_databook.py
(the extractor writes CSVs to output/, which this script reads)

Design rules (the same ones an FDD team follows):
- Source tabs hold numbers exactly as filed, in blue, each with its PDF page.
- Every other tab is formulas that link back to source tabs. No typed results.
- Judgement lives in switches (1 = apply, 0 = ignore) on the QoE_Bridge and
  Net_Debt tabs, and in the IPO price on the Valuation tab.
- Amounts are in Rs million, as in the filing. FY26 = year to 31 March 2026.
"""
import sys
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "extractor"))
from filing_notes import NOTES, Q1_FY27, SOURCE_URL  # noqa: E402
OUT_DIR = ROOT / "output"
DATABOOK = ROOT / "databook" / "Swara_QoE_Databook.xlsx"

YEARS = ["FY24", "FY25", "FY26"]
YC = {"FY24": "D", "FY25": "E", "FY26": "F"}  # year -> column, oldest on the left

# ---------- styles ----------
FONT = "Arial"
F_BASE = Font(name=FONT, size=10)
F_INPUT = Font(name=FONT, size=10, color="0000FF")
F_LINK = Font(name=FONT, size=10, color="008000")
F_BOLD = Font(name=FONT, size=10, bold=True)
F_TITLE = Font(name=FONT, size=14, bold=True, color="1F2937")
F_SUB = Font(name=FONT, size=10, italic=True, color="6B7280")
F_HEAD = Font(name=FONT, size=10, bold=True, color="FFFFFF")
FILL_HEAD = PatternFill("solid", fgColor="1F3A5F")
FILL_SECTION = PatternFill("solid", fgColor="E8EEF5")
FILL_KEY = PatternFill("solid", fgColor="FFFF00")
FILL_TOTAL = PatternFill("solid", fgColor="F3F4F6")
THIN = Side(style="thin", color="9CA3AF")
B_TOP = Border(top=THIN)

NUM = '#,##0.0;(#,##0.0);"-"'
INT = '#,##0;(#,##0);"-"'
PCT = '0.0%;(0.0%);"-"'
MULT = '0.0"x";(0.0"x");"-"'
DAYS = '0" days";(0" days");"-"'


class Book:
    """Keeps track of where each named line lives, so formulas can refer to it by key."""

    def __init__(self):
        self.wb = Workbook()
        self.wb.remove(self.wb.active)
        self.rows = {}  # key -> (sheet name, row)

    def sheet(self, name, title, subtitle, widths=(46, 9, 9, 13, 13, 13, 60)):
        ws = self.wb.create_sheet(name)
        ws.sheet_view.showGridLines = False
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws["A1"] = title
        ws["A1"].font = F_TITLE
        ws["A2"] = subtitle
        ws["A2"].font = F_SUB
        return ws

    def ref(self, key, year=None, col=None, absolute=False):
        sheet, row = self.rows[key]
        c = col or YC[year]
        r = f"${c}${row}" if absolute else f"{c}{row}"
        return f"{sheet}!{r}"

    def local(self, key, year):
        return f"{YC[year]}{self.rows[key][1]}"


def header(ws, row, labels=("Line item", "Note", "PDF page", "FY24", "FY25", "FY26", "Comment / source")):
    for i, lab in enumerate(labels, start=1):
        c = ws.cell(row=row, column=i, value=lab)
        c.font = F_HEAD
        c.fill = FILL_HEAD
        c.alignment = Alignment(horizontal="center" if i > 1 else "left", vertical="center")
    ws.freeze_panes = ws.cell(row=row + 1, column=2)


def section(ws, row, text, ncols=7):
    ws.cell(row=row, column=1, value=text).font = F_BOLD
    for col in range(1, ncols + 1):
        ws.cell(row=row, column=col).fill = FILL_SECTION


def put_line(bk, ws, row, key, label, values=None, formulas=None, note="", page="", comment="",
             fmt=NUM, bold=False, total=False, kind="formula"):
    """values: dict year->number (hardcoded, blue). formulas: dict year->formula string."""
    ws.cell(row=row, column=1, value=label).font = F_BOLD if bold else F_BASE
    if note != "":
        ws.cell(row=row, column=2, value=note).font = F_BASE
        ws.cell(row=row, column=2).alignment = Alignment(horizontal="center")
    if page != "":
        ws.cell(row=row, column=3, value=page).font = F_BASE
        ws.cell(row=row, column=3).alignment = Alignment(horizontal="center")
    for y in YEARS:
        c = ws.cell(row=row, column=" DEF".index(YC[y]) + 3)
        if values is not None:
            c.value = values.get(y)
            c.font = Font(name=FONT, size=10, color="0000FF", bold=bold)
        elif formulas is not None:
            c.value = formulas.get(y)
            green = kind == "link"
            c.font = Font(name=FONT, size=10, color="008000" if green else "000000", bold=bold)
        c.number_format = fmt
    if comment:
        ws.cell(row=row, column=7, value=comment).font = F_SUB
        ws.cell(row=row, column=7).alignment = Alignment(wrap_text=True, vertical="top")
    if total:
        for col in range(1, 8):
            ws.cell(row=row, column=col).border = B_TOP
            ws.cell(row=row, column=col).fill = FILL_TOTAL
    if key:
        bk.rows[key] = (ws.title, row)
    return row + 1


# ---------- source data ----------
PL_KEYS = ["rev", "oi", "total_income", "materials", "stock_purchase", "inv_change", "emp", "esop", "fin",
           "dep", "oth_exp", "total_exp", "pbt", "cur_tax", "prior_tax", "def_tax", "total_tax", "pat",
           "oci_remeas", "oci_tax", "oci_total", "tci", "eps_basic", "eps_diluted"]
PL_TOTALS = {"total_income", "total_exp", "pbt", "total_tax", "pat", "tci"}

BS_ROWS = [  # key, clean label, is_total
    ("ppe", "Property, plant and equipment", False), ("cwip", "Capital work-in-progress", False),
    ("rou", "Right-of-use assets", False), ("goodwill", "Goodwill", False),
    ("intang", "Other intangible assets", False), ("nc_fin_assets", "Other non-current financial assets", False),
    ("dta", "Deferred tax assets (net)", False), ("nc_tax_assets", "Income tax assets (non-current)", False),
    ("nc_other", "Other non-current assets", False), ("total_nca", "Total non-current assets", True),
    ("inventories", "Inventories", False), ("receivables", "Trade receivables", False),
    ("cash", "Cash and cash equivalents", False), ("other_bank", "Other bank balances", False),
    ("loans", "Loans", False), ("cur_fin_assets", "Other current financial assets", False),
    ("cur_tax_assets", "Income tax assets (current)", False), ("other_cur_assets", "Other current assets", False),
    ("total_ca", "Total current assets", True), ("total_assets", "Total assets", True),
    ("share_cap", "Equity share capital", False), ("equity_instr", "Instrument entirely equity in nature", False),
    ("other_equity", "Other equity", False), ("total_equity", "Total equity", True),
    ("nc_borrow", "Non-current borrowings", False), ("nc_lease", "Non-current lease liabilities", False),
    ("nc_other_fin_liab", "Other non-current financial liabilities", False),
    ("nc_prov", "Non-current provisions", False), ("dtl", "Deferred tax liabilities (net)", False),
    ("nc_other_liab", "Other non-current liabilities (deferred grants)", False),
    ("total_ncl", "Total non-current liabilities", True),
    ("cur_borrow", "Current borrowings", False), ("cur_lease", "Current lease liabilities", False),
    ("ap_msme", "Trade payables: micro and small enterprises", False),
    ("ap_other", "Trade payables: other creditors", False),
    ("cur_other_fin_liab", "Other current financial liabilities", False),
    ("other_cur_liab", "Other current liabilities", False), ("cur_prov", "Current provisions", False),
    ("cur_tax_liab", "Current tax liability (net)", False), ("total_cl", "Total current liabilities", True),
    ("total_liab", "Total liabilities", True), ("total_eq_liab", "Total equity and liabilities", True),
]

CF_KEYS = {  # substring of the filed label -> key
    "Restated profit before tax": "cf_pbt",
    "Income from government grant": "cf_grant_income",
    "Operating profit before working capital changes": "cf_op_before_wc",
    "Cash generated from operating activities": "cf_cash_gen",
    "Income tax paid": "cf_tax_paid",
    "Net cash flows generated from operating activities": "cfo",
    "Payment for property, plant and equipment": "capex",
    "Receipt of government grant": "grant_receipt",
    "Net cash flow used in investing activities": "cfi",
    "financing activities (C)": "cff",
    "Cash and cash equivalents at the end of the year": "closing_cash",
    "Proceeds from long term borrowings": "lt_borrow_in",
    "Repayment from long term borrowings": "lt_borrow_out",
    "Interest paid on borrowings": "interest_paid",
}
# Loose peers. One source, one date: Yahoo Finance trailing multiples, 15 Dec 2026.
PEER_SOURCE = "Yahoo Finance trailing multiples (enterpriseToEbitda, trailingPE, grossMargins), retrieved 15 Dec 2026"
PEERS = [  # name, EV/EBITDA, P/E, gross margin, why only loosely comparable
    ("Procter & Gamble Hygiene and Health Care", 19.83, 28.27, 0.6148, "Closest category (feminine hygiene, sells Pampers), but debt-free MNC brand"),
    ("Honasa Consumer (Mamaearth)", 53.72, 60.70, 0.6953, "Baby and personal care brand, digital-first, asset-light"),
    ("Dabur India", 26.44, 34.80, 0.4763, "Diversified FMCG with baby care, large and cash-rich"),
    ("Marico", 47.59, 61.38, 0.4540, "Personal care brands, priced for growth"),
    ("Colgate-Palmolive (India)", 23.81, 34.27, 0.6907, "Mature, debt-free personal care"),
]
SWARA_PRICE_NOW = 91.51

CF_TOTALS = {"cf_op_before_wc", "cf_cash_gen", "cfo", "cfi", "cff", "closing_cash"}

def load_csv(name):
    return pd.read_csv(OUT_DIR / f"{name}.csv")


def build():
    bk = Book()
    pl = load_csv("profit_and_loss")
    bs = load_csv("balance_sheet")
    cf = load_csv("cash_flow")
    assert len(pl) == len(PL_KEYS), f"P&L has {len(pl)} lines, expected {len(PL_KEYS)}"
    assert len(bs) == len(BS_ROWS), f"Balance sheet has {len(bs)} lines, expected {len(BS_ROWS)}"

    cover = bk.sheet("Cover", "Swara Baby Products: quality-of-earnings databook",
                     "Built from the RHP's restated consolidated financials (26 Nov 2026). Rs million unless stated. FY = year to 31 March.",
                     widths=(28, 90, 12, 12, 12, 12, 12))
    dash = bk.sheet("Dashboard", "Dashboard: what the business really earns",
                    "Everything on this tab is a formula. Change switches on QoE_Bridge or Net_Debt, or the price on Valuation.")

    # ---- Source tabs ----
    def source_tab(name, title, df, keys, labels=None, totals=()):
        ws = bk.sheet(name, title, f"As filed. Values in blue are typed from the extractor output. Source: RHP, {SOURCE_URL}")
        header(ws, 4)
        r = 5
        for i, row in df.iterrows():
            key = keys[i]
            label = labels[i] if labels else row["line_item"]
            r = put_line(bk, ws, r, key, label, values={"FY24": row["FY24"], "FY25": row["FY25"], "FY26": row["FY26"]},
                         note=("" if pd.isna(row["note"]) else str(row["note"])), page=int(row["pdf_page"]),
                         bold=key in totals, total=key in totals)
        return ws

    source_tab("Src_PL", "Source: restated profit and loss", pl, PL_KEYS, totals=PL_TOTALS)
    source_tab("Src_BS", "Source: restated balance sheet", bs, [k for k, _, _ in BS_ROWS],
               labels=[l for _, l, _ in BS_ROWS], totals={k for k, _, t in BS_ROWS if t})

    cf_main = cf[cf["pdf_page"] == cf["pdf_page"].min()].reset_index(drop=True)
    cf_keys = []
    for i, row in cf_main.iterrows():
        key = next((v for k, v in CF_KEYS.items() if k.lower() in str(row["line_item"]).lower()), f"cf_line_{i}")
        cf_keys.append(key)
    source_tab("Src_CF", "Source: restated cash flow", cf_main, cf_keys, totals=CF_TOTALS)

    ws = bk.sheet("Src_Notes", "Source: notes to the accounts",
                  "Typed from the RHP notes (blue). Each line cites its note and PDF page; extractor/verify_notes.py checks every one. Blank = not disclosed.")
    header(ws, 4)
    r = 5
    for item in NOTES:
        if item[1] is None:
            section(ws, r, item[0])
            r += 1
            continue
        key, label, note, page, vals, comment = item
        r = put_line(bk, ws, r, key, label, values=dict(zip(YEARS, vals)), note=note, page=page, comment=comment)

    # helpers to write formula lines
    def link(key, y):
        return f"={bk.ref(key, y)}"

    def f_all(expr):
        """expr: function(year) -> formula body (without '=')."""
        return {y: "=" + expr(y) for y in YEARS}

    R = bk.ref

    # ---- PL_Summary ----
    ws = bk.sheet("PL_Summary", "P&L summary: operating profit vs reported profit",
                  "Rebuilds the P&L in analysis format. Operating EBITDA leaves out other income; the company's EBITDA includes it.")
    header(ws, 4)
    r = 5
    section(ws, r, "Revenue and gross margin"); r += 1
    r = put_line(bk, ws, r, "s_rev", "Revenue from operations", formulas=f_all(lambda y: R("rev", y)), kind="link")
    r = put_line(bk, ws, r, "s_growth", "  Growth",
                 formulas={"FY24": None, "FY25": f"={bk.local('s_rev','FY25')}/{bk.local('s_rev','FY24')}-1",
                           "FY26": f"={bk.local('s_rev','FY26')}/{bk.local('s_rev','FY25')}-1"}, fmt=PCT)
    r = put_line(bk, ws, r, "s_cogs", "Cost of goods sold",
                 formulas=f_all(lambda y: f"-({R('materials', y)}+{R('stock_purchase', y)}+{R('inv_change', y)})"),
                 comment="Materials + traded goods + change in inventories")
    r = put_line(bk, ws, r, "s_gm", "Gross margin", formulas=f_all(lambda y: f"{bk.local('s_rev', y)}+{bk.local('s_cogs', y)}"),
                 bold=True, total=True)
    r = put_line(bk, ws, r, "s_gm_pct", "  Gross margin %", formulas=f_all(lambda y: f"{bk.local('s_gm', y)}/{bk.local('s_rev', y)}"), fmt=PCT)
    section(ws, r, "Operating costs"); r += 1
    r = put_line(bk, ws, r, "s_emp", "Employee costs (incl. share-based pay)",
                 formulas=f_all(lambda y: f"-({R('emp', y)}+{R('esop', y)})"))
    r = put_line(bk, ws, r, "s_adv", "  of which advertising and promotion", formulas=f_all(lambda y: f"-{R('n_adv', y)}"),
                 comment="Shown inside other expenses below")
    r = put_line(bk, ws, r, "s_oth", "Other expenses", formulas=f_all(lambda y: f"-{R('oth_exp', y)}"))
    r = put_line(bk, ws, r, "s_op_ebitda", "Operating EBITDA (before other income)",
                 formulas=f_all(lambda y: f"{bk.local('s_gm', y)}+{bk.local('s_emp', y)}+{bk.local('s_oth', y)}"), bold=True, total=True)
    r = put_line(bk, ws, r, "s_op_margin", "  Operating EBITDA margin",
                 formulas=f_all(lambda y: f"{bk.local('s_op_ebitda', y)}/{bk.local('s_rev', y)}"), fmt=PCT)
    r = put_line(bk, ws, r, "s_oi", "Other income", formulas=f_all(lambda y: R("oi", y)), kind="link")
    r = put_line(bk, ws, r, "s_rep_ebitda", "Reported EBITDA (company definition)",
                 formulas=f_all(lambda y: f"{bk.local('s_op_ebitda', y)}+{bk.local('s_oi', y)}"), bold=True, total=True,
                 comment="Matches the company's KPI (see Checks)")
    r = put_line(bk, ws, r, "s_rep_margin", "  Reported EBITDA margin",
                 formulas=f_all(lambda y: f"{bk.local('s_rep_ebitda', y)}/{bk.local('s_rev', y)}"), fmt=PCT)
    section(ws, r, "Below EBITDA"); r += 1
    r = put_line(bk, ws, r, "s_dep", "Depreciation and amortisation", formulas=f_all(lambda y: f"-{R('dep', y)}"))
    r = put_line(bk, ws, r, "s_fin", "Finance costs", formulas=f_all(lambda y: f"-{R('fin', y)}"))
    r = put_line(bk, ws, r, "s_pbt", "Profit before tax",
                 formulas=f_all(lambda y: f"{bk.local('s_rep_ebitda', y)}+{bk.local('s_dep', y)}+{bk.local('s_fin', y)}"),
                 bold=True, total=True)
    r = put_line(bk, ws, r, "s_tax", "Tax", formulas=f_all(lambda y: f"-{R('total_tax', y)}"))
    r = put_line(bk, ws, r, "s_pat", "Profit after tax", formulas=f_all(lambda y: f"{bk.local('s_pbt', y)}+{bk.local('s_tax', y)}"),
                 bold=True, total=True)
    r = put_line(bk, ws, r, "s_etr", "  Effective tax rate", formulas=f_all(lambda y: f"-{bk.local('s_tax', y)}/{bk.local('s_pbt', y)}"), fmt=PCT)
    section(ws, r, "How much profit comes from other income?"); r += 1
    r = put_line(bk, ws, r, "s_oi_pbt", "Other income as % of profit before tax",
                 formulas=f_all(lambda y: f"{bk.local('s_oi', y)}/{bk.local('s_pbt', y)}"), fmt=PCT, bold=True)
    r = put_line(bk, ws, r, "s_grant_pbt", "Government grant income as % of profit before tax",
                 formulas=f_all(lambda y: f"{R('n_grant_income', y)}/{bk.local('s_pbt', y)}"), fmt=PCT)

    # ---- Revenue ----
    ws = bk.sheet("Revenue", "Revenue quality: mix, discounts, customers",
                  "Who buys, what they buy, and how much of it depends on related parties.")
    header(ws, 4)
    r = 5
    section(ws, r, "Mix"); r += 1
    r = put_line(bk, ws, r, "v_rev", "Revenue from operations", formulas=f_all(lambda y: R("rev", y)), kind="link", bold=True)
    r = put_line(bk, ws, r, "v_diaper_pct", "Diapers as % of revenue", formulas=f_all(lambda y: f"{R('n_diapers', y)}/{bk.local('v_rev', y)}"), fmt=PCT)
    r = put_line(bk, ws, r, "v_export_pct", "Exports as % of revenue", formulas=f_all(lambda y: f"{R('n_export', y)}/{bk.local('v_rev', y)}"), fmt=PCT)
    r = put_line(bk, ws, r, "v_disc_pct", "Discounts and returns as % of contracted price",
                 formulas=f_all(lambda y: f"({R('n_discounts', y)}+{R('n_returns', y)})/{R('n_gross_rev', y)}"), fmt=PCT,
                 comment="A jump means list prices overstate what customers really pay")
    r = put_line(bk, ws, r, "v_check_gross", "Check: contracted price less discounts and returns minus revenue",
                 formulas=f_all(lambda y: f"{R('n_gross_rev', y)}-{R('n_discounts', y)}-{R('n_returns', y)}-{bk.local('v_rev', y)}"))
    section(ws, r, "Customer concentration"); r += 1
    r = put_line(bk, ws, r, "v_top3_pct", "Top 3 customers as % of revenue", formulas=f_all(lambda y: f"{R('n_top3', y)}/{bk.local('v_rev', y)}"), fmt=PCT)
    r = put_line(bk, ws, r, "v_bb_pct", "Brainbees (parent) as % of revenue",
                 formulas=f_all(lambda y: f"{R('n_rp_brainbees_sales', y)}/{bk.local('v_rev', y)}"), fmt=PCT, bold=True)
    r = put_line(bk, ws, r, "v_rp_sales", "All sales to related parties",
                 formulas=f_all(lambda y: "+".join(R(k, y) for k in ["n_rp_brainbees_sales", "n_rp_ka_sales", "n_rp_fc_trading",
                                                                       "n_rp_fc_retail", "n_rp_kairos_sales"])))
    r = put_line(bk, ws, r, "v_rp_pct", "Related-party sales as % of revenue",
                 formulas=f_all(lambda y: f"{bk.local('v_rp_sales', y)}/{bk.local('v_rev', y)}"), fmt=PCT, bold=True)
    r = put_line(bk, ws, r, "v_nonrp_rev", "Revenue from unrelated customers",
                 formulas=f_all(lambda y: f"{bk.local('v_rev', y)}-{bk.local('v_rp_sales', y)}"))
    r = put_line(bk, ws, r, "v_nonrp_growth", "  Growth in unrelated-customer revenue",
                 formulas={"FY24": None, "FY25": f"={bk.local('v_nonrp_rev','FY25')}/{bk.local('v_nonrp_rev','FY24')}-1",
                           "FY26": f"={bk.local('v_nonrp_rev','FY26')}/{bk.local('v_nonrp_rev','FY25')}-1"}, fmt=PCT)
    section(ws, r, "Pro forma for the K.A. Enterprises (Hygiene) acquisition"); r += 1
    r = put_line(bk, ws, r, "v_pf_rev", "FY26 revenue if K.A. Enterprises (Hygiene) was owned all year",
                 formulas={"FY26": f"={bk.local('v_rev','FY26')}+{R('n_ka_pf_rev','FY26')}"},
                 comment="Note 53: acquired 25 Dec 2025, so FY26 includes only about 3 months")
    r = put_line(bk, ws, r, "v_pf_growth", "  Pro forma growth vs FY25", formulas={"FY26": f"={bk.local('v_pf_rev','FY26')}/{bk.local('v_rev','FY25')}-1"}, fmt=PCT,
                 comment="Not like-for-like: FY25 excludes K.A. entirely. A full pro forma needs its FY25 numbers (ask management)")

    # ---- RPT ----
    ws = bk.sheet("Related_Parties", "Related parties: who the company deals with inside the family",
                  "Brainbees (FirstCry's parent) owns Swara, is its biggest customer, lends it money and rents its space.")
    header(ws, 4)
    r = 5
    section(ws, r, "Sales and purchases"); r += 1
    for k, lab in [("n_rp_brainbees_sales", "Sales to Brainbees (parent)"), ("n_rp_ka_sales", "Sales to M/s K.A. Enterprises"),
                   ("n_rp_fc_trading", "Sales to Firstcry Trading Company"), ("n_rp_fc_retail", "Sales to Firstcry Retail DWC LLC"),
                   ("n_rp_kairos_sales", "Sales to Kairos Hygiene")]:
        r = put_line(bk, ws, r, "rp_" + k, lab, formulas=f_all(lambda y, k=k: R(k, y)), kind="link")
    r = put_line(bk, ws, r, "rp_sales_total", "Total related-party sales",
                 formulas=f_all(lambda y: f"SUM({YC[y]}{r-5}:{YC[y]}{r-1})"), bold=True, total=True)
    r = put_line(bk, ws, r, "rp_sales_pct", "  as % of revenue", formulas=f_all(lambda y: f"{bk.local('rp_sales_total', y)}/{R('rev', y)}"), fmt=PCT)
    r = put_line(bk, ws, r, "rp_purch", "Purchases from related parties (Kairos, K.A.)",
                 formulas=f_all(lambda y: f"{R('n_rp_kairos_purch', y)}+{R('n_rp_ka_purch', y)}"))
    r = put_line(bk, ws, r, "rp_purch_pct", "  as % of raw material purchases",
                 formulas=f_all(lambda y: f"{bk.local('rp_purch', y)}/{R('n_purchases', y)}"), fmt=PCT)
    section(ws, r, "Money flows with Brainbees"); r += 1
    r = put_line(bk, ws, r, "rp_bb_loan", "Loans from Brainbees (year end)",
                 formulas=f_all(lambda y: f"{R('n_bb_loan_nc', y)}+{R('n_bb_loan_c', y)}"))
    r = put_line(bk, ws, r, "rp_bb_int", "Interest paid to Brainbees", formulas=f_all(lambda y: R("n_rp_bb_interest", y)), kind="link")
    r = put_line(bk, ws, r, "rp_bb_rate", "  Implied interest rate",
                 formulas=f_all(lambda y: f"{bk.local('rp_bb_int', y)}/{bk.local('rp_bb_loan', y)}"), fmt=PCT,
                 comment="Note 25 says 8%. Compare with the bank rate on term loans")
    r = put_line(bk, ws, r, "rp_bb_rent", "Rent received from Brainbees", formulas=f_all(lambda y: R("n_rp_bb_rent", y)), kind="link",
                 comment="New in FY26 and booked in other income")
    r = put_line(bk, ws, r, "rp_bb_adv", "Advance received from Brainbees", formulas=f_all(lambda y: R("n_rp_bb_advance", y)), kind="link",
                 comment="Customer paying in advance: helps cash, ask why it started in FY26")
    section(ws, r, "People"); r += 1
    r = put_line(bk, ws, r, "rp_alok", "Remuneration: Alok Birla (MD)", formulas=f_all(lambda y: R("n_rp_alok", y)), kind="link")
    r = put_line(bk, ws, r, "rp_udit", "Remuneration: Udit Alok Birla (relative)", formulas=f_all(lambda y: R("n_rp_udit", y)), kind="link")
    r = put_line(bk, ws, r, "rp_udit_growth", "  Growth",
                 formulas={"FY24": None, "FY25": f"={bk.local('rp_udit','FY25')}/{bk.local('rp_udit','FY24')}-1",
                           "FY26": f"={bk.local('rp_udit','FY26')}/{bk.local('rp_udit','FY25')}-1"}, fmt=PCT)

    # ---- QoE bridge ----
    ws = bk.sheet("QoE_Bridge", "QoE bridge: reported EBITDA to adjusted EBITDA",
                  "Switch column: 1 = apply the adjustment, 0 = ignore it. Yellow cells are the judgement calls.",
                  widths=(52, 9, 16, 13, 13, 13, 70))
    header(ws, 4, ("Adjustment", "Switch", "Type", "FY24", "FY25", "FY26", "Why (and where in the RHP)"))
    r = 5
    r = put_line(bk, ws, r, "q_rep", "Reported EBITDA (company definition)", formulas=f_all(lambda y: R("s_rep_ebitda", y)),
                 kind="link", bold=True, total=True)
    first_adj = r
    adjustments = [
        ("q_int", "Interest income", 1, "Non-operating",
         lambda y: f"-({R('n_int_fd', y)}+{R('n_int_secdep', y)}+{R('n_int_taxref', y)}+{R('n_int_rploan', y)})",
         "Finance income belongs below EBITDA, next to finance costs. Note 31, p398"),
        ("q_sub", "Interest on subsidy (earlier period)", 1, "Out of period",
         lambda y: f"-{R('n_int_subsidy', y)}",
         "Note 55 (p424) says the FY26 Rs 26.98m relates to the previous period"),
        ("q_grant_unrec", "Grant recognised with no cash received", 1, "Non-cash, at risk",
         lambda y: f"-{R('n_grant_unreceived', y)}",
         "Rs 139.81m booked as income in FY26 with nothing received by 31 March 2026; Rs 84.50m arrived by 30 June 2026. Note 55, p424"),
        ("q_grant_pli", "PLI incentive amortised", 1, "Government support",
         lambda y: f"-{R('n_grant_pli', y)}",
         "Time-limited scheme tied to targets. The middle case keeps it as operating; switch off to do that here. Note 55; grant table p443"),
        ("q_grant_other", "Other government grant income", 1, "Government support",
         lambda y: f"-({R('n_grant_income', y)}-{R('n_grant_unreceived', y)}-{R('n_grant_pli', y)})",
         "Mostly capital grants spread over asset lives (state investment subsidies). Not cash from customers. Note 31, p398"),
        ("q_rent", "Rental income from Brainbees", 1, "Non-core, related party",
         lambda y: f"-{R('n_rent_income', y)}",
         "A diaper maker earning rent from its parent is not core trading. Notes 31 and 42"),
        ("q_fx", "Foreign exchange (remove gains, add back losses)", 0, "Judgement",
         lambda y: f"-{R('n_fx_gain', y)}+{R('n_fx_loss', y)}",
         "Off by default: about 40% of purchases are imported, so FX is part of running the business. Notes 31 and 38"),
        ("q_other_oi", "Other one-off income (insurance, write-backs, misc.)", 1, "Non-recurring",
         lambda y: f"-({R('n_insurance', y)}+{R('n_written_back', y)}+{R('n_misc_income', y)})",
         "Irregular items with no link to sales. Note 31, p398"),
        ("q_esop", "Add back share-based payment (granted by parent)", 0, "Non-cash",
         lambda y: f"+{R('esop', y)}",
         "Off by default to stay conservative: staff cost is real even if the parent pays it. Note 35B"),
        ("q_pf_ka", "Pro forma: full year of K.A. Enterprises (Hygiene)", 0, "Pro forma",
         lambda y: f"+{R('n_ka_pf_pbt', y)}" if y == "FY26" else "0",
         "Off by default: the filing gives profit before tax, not EBITDA, so this is only a proxy. Note 53, p420"),
    ]
    for key, label, default, typ, expr, why in adjustments:
        ws.cell(row=r, column=1, value=label).font = F_BASE
        sw = ws.cell(row=r, column=2, value=default)
        sw.font = F_INPUT
        sw.fill = FILL_KEY
        sw.alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=3, value=typ).font = F_SUB
        for y in YEARS:
            c = ws[f"{YC[y]}{r}"]
            c.value = f"=$B{r}*({expr(y)})"
            c.number_format = NUM
            c.font = F_BASE
        ws.cell(row=r, column=7, value=why).font = F_SUB
        ws.cell(row=r, column=7).alignment = Alignment(wrap_text=True, vertical="top")
        bk.rows[key] = (ws.title, r)
        r += 1
    last_adj = r - 1
    adj_expr = {key: expr for key, _, _, _, expr, _ in adjustments}
    r = put_line(bk, ws, r, "q_total_adj", "Total adjustments",
                 formulas=f_all(lambda y: f"SUM({YC[y]}{first_adj}:{YC[y]}{last_adj})"), bold=True, total=True)
    r = put_line(bk, ws, r, "q_adj", "Adjusted EBITDA", formulas=f_all(lambda y: f"{bk.local('q_rep', y)}+{bk.local('q_total_adj', y)}"),
                 bold=True, total=True)
    r = put_line(bk, ws, r, "q_adj_margin", "  Adjusted EBITDA margin", formulas=f_all(lambda y: f"{bk.local('q_adj', y)}/{R('rev', y)}"), fmt=PCT)
    r = put_line(bk, ws, r, "q_rep_margin", "  Reported EBITDA margin", formulas=f_all(lambda y: f"{bk.local('q_rep', y)}/{R('rev', y)}"), fmt=PCT)
    r = put_line(bk, ws, r, "q_gap_pct", "  Adjusted as % of reported", formulas=f_all(lambda y: f"{bk.local('q_adj', y)}/{bk.local('q_rep', y)}"), fmt=PCT, bold=True)
    r += 1
    section(ws, r, "Three cases: how far could a reasonable person disagree? (fixed sets, not affected by the switches)"); r += 1
    cases = [
        ("q_case_light", "Light (seller's view): finance income, prior-period and one-offs only",
         ["q_int", "q_sub", "q_other_oi"], "Grants and rent stay in EBITDA"),
        ("q_case_mid", "Middle: also rent and capital grants; PLI kept as operating",
         ["q_int", "q_sub", "q_other_oi", "q_rent", "q_grant_unrec", "q_grant_other"],
         "PLI is paid per unit produced, so some buyers treat it as operating while the scheme runs"),
        ("q_case_strict", "Strict (buyer's view, base case): all other income out",
         ["q_int", "q_sub", "q_other_oi", "q_rent", "q_grant_unrec", "q_grant_other", "q_grant_pli"],
         "Equals operating EBITDA. Matches the default switches above"),
    ]
    for key, label, keys, why in cases:
        r = put_line(bk, ws, r, key, label,
                     formulas=f_all(lambda y, keys=keys: f"{bk.local('q_rep', y)}" + "".join(f"+({adj_expr[k](y)})" for k in keys)),
                     comment=why, bold=key == "q_case_strict")
        r = put_line(bk, ws, r, key + "_pct", "  as % of reported",
                     formulas=f_all(lambda y, key=key: f"{bk.local(key, y)}/{bk.local('q_rep', y)}"), fmt=PCT)
    r += 1
    section(ws, r, "Adjusted profit after tax (for the P/E check)"); r += 1
    ws.cell(row=r, column=1, value="Tax rate applied to adjustments").font = F_BASE
    tr = ws.cell(row=r, column=2, value=0.25168)
    tr.font = F_INPUT; tr.fill = FILL_KEY; tr.number_format = '0.000%'
    ws.cell(row=r, column=7, value="Concessional rate the group uses: 22% + 10% surcharge + 4% cess = 25.168%. RHP p402 (Note 39 tax reconciliation) and p186").font = F_SUB
    bk.rows["q_tax_rate"] = (ws.title, r)
    r += 1
    r = put_line(bk, ws, r, "q_rep_pat", "Reported profit after tax", formulas=f_all(lambda y: R("pat", y)), kind="link")
    r = put_line(bk, ws, r, "q_adj_pat", "Adjusted profit after tax",
                 formulas=f_all(lambda y: f"{bk.local('q_rep_pat', y)}+{bk.local('q_total_adj', y)}*(1-$B${bk.rows['q_tax_rate'][1]})"), bold=True, total=True)
    r += 1
    section(ws, r, "Cross-check"); r += 1
    r = put_line(bk, ws, r, "q_op", "Operating EBITDA with all other income removed", formulas=f_all(lambda y: R("s_op_ebitda", y)), kind="link",
                 comment="With every switch on except FX, ESOP and pro forma, adjusted EBITDA should land close to this")

    # ---- NWC ----
    ws = bk.sheet("NWC", "Net working capital: cash tied up in running the business",
                  "Trade working capital = receivables + inventories - payables - customer advances. Year-end balances.")
    header(ws, 4)
    r = 5
    r = put_line(bk, ws, r, "w_ar", "Trade receivables", formulas=f_all(lambda y: R("receivables", y)), kind="link")
    r = put_line(bk, ws, r, "w_inv", "Inventories", formulas=f_all(lambda y: R("inventories", y)), kind="link")
    r = put_line(bk, ws, r, "w_ap", "Trade payables", formulas=f_all(lambda y: f"-({R('ap_msme', y)}+{R('ap_other', y)})"))
    r = put_line(bk, ws, r, "w_adv", "Revenue received in advance", formulas=f_all(lambda y: f"-{R('n_rev_advance', y)}"))
    r = put_line(bk, ws, r, "w_nwc", "Trade working capital",
                 formulas=f_all(lambda y: f"SUM({YC[y]}5:{YC[y]}8)"), bold=True, total=True)
    r = put_line(bk, ws, r, "w_nwc_pct", "  as % of revenue", formulas=f_all(lambda y: f"{bk.local('w_nwc', y)}/{R('rev', y)}"), fmt=PCT)
    section(ws, r, "Days (365-day year)"); r += 1
    r = put_line(bk, ws, r, "w_dso", "Receivable days (on revenue)", formulas=f_all(lambda y: f"{bk.local('w_ar', y)}/{R('rev', y)}*365"), fmt=DAYS)
    r = put_line(bk, ws, r, "w_dio", "Inventory days (on cost of goods sold)",
                 formulas=f_all(lambda y: f"{bk.local('w_inv', y)}/-{R('s_cogs', y)}*365"), fmt=DAYS)
    r = put_line(bk, ws, r, "w_dpo", "Payable days (on cost of goods sold)",
                 formulas=f_all(lambda y: f"-{bk.local('w_ap', y)}/-{R('s_cogs', y)}*365"), fmt=DAYS)
    r = put_line(bk, ws, r, "w_ccc", "Cash conversion cycle",
                 formulas=f_all(lambda y: f"{bk.local('w_dso', y)}+{bk.local('w_dio', y)}-{bk.local('w_dpo', y)}"), fmt=DAYS, bold=True, total=True)
    section(ws, r, "Receivable quality"); r += 1
    r = put_line(bk, ws, r, "w_over6", "Receivables more than 6 months past due, % of gross",
                 formulas=f_all(lambda y: f"{R('n_ar_over6m', y)}/{R('n_ar_gross', y)}"), fmt=PCT)
    section(ws, r, "Normalised level (the 'peg' a buyer would expect)"); r += 1
    r = put_line(bk, ws, r, "w_avg_pct", "Average trade working capital % of revenue, FY24-FY26",
                 formulas={"FY26": f"=AVERAGE(D{bk.rows['w_nwc_pct'][1]}:F{bk.rows['w_nwc_pct'][1]})"}, fmt=PCT)
    r = put_line(bk, ws, r, "w_peg", "Normalised working capital at FY26 revenue",
                 formulas={"FY26": f"={bk.local('w_avg_pct','FY26')}*{R('rev','FY26')}"})
    r = put_line(bk, ws, r, "w_vs_peg", "FY26 actual minus normalised (positive = more cash tied up than usual)",
                 formulas={"FY26": f"={bk.local('w_nwc','FY26')}-{bk.local('w_peg','FY26')}"}, bold=True,
                 comment="Only three year-ends: real FDD uses 12-24 month-ends. Ask management for monthly balances")
    r = put_line(bk, ws, r, "w_q1_pct", "Sense check: 30 Jun 2026 working capital, % of Q1 revenue x 4",
                 formulas={"FY26": "=Q1_FY27!D__Q1ROW__"}, fmt=PCT,
                 comment="A fourth data point from the RHP's quarter. Annualising one quarter ignores seasonality, so it is shown, not averaged in")
    r += 1
    ws.cell(row=r, column=1, value="Limitation").font = F_BOLD
    ws.cell(row=r, column=2, value=("A real peg averages 12-24 month-end balances to strip out seasonality and year-end "
                                    "window dressing. Public filings give only year-ends (plus one quarter), so this peg is "
                                    "indicative. A negative gap means the year-end looks leaner than usual: ask whether "
                                    "supplier payments were held back.")).font = F_SUB
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=7)
    ws.cell(row=r, column=2).alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[r].height = 42

    # ---- Net debt ----
    ws = bk.sheet("Net_Debt", "Net debt and debt-like items: what the company really owes",
                  "Switch column: 1 = count the item as debt. Balances at 31 March.", widths=(52, 9, 16, 13, 13, 13, 70))
    header(ws, 4, ("Item", "Switch", "Type", "FY24", "FY25", "FY26", "Why (and where in the RHP)"))
    r = 5
    section(ws, r, "Borrowings"); r += 1
    borrow_first = r
    for k in ["n_term_loans", "n_vehicle_nc", "n_bb_loan_nc", "n_cc", "n_od", "n_wcdl", "n_vehicle_c", "n_cmltd",
              "n_int_accr_bank", "n_bb_loan_c", "n_int_accr_rp"]:
        label = next(i[1] for i in NOTES if i[0] == k)
        r = put_line(bk, ws, r, "d_" + k, label, formulas=f_all(lambda y, k=k: R(k, y)), kind="link")
    r = put_line(bk, ws, r, "d_borrow", "Total borrowings", formulas=f_all(lambda y: f"SUM({YC[y]}{borrow_first}:{YC[y]}{r-1})"),
                 bold=True, total=True)
    r = put_line(bk, ws, r, "d_cash", "Less: cash and other bank balances",
                 formulas=f_all(lambda y: f"-({R('cash', y)}+{R('other_bank', y)})"))
    r = put_line(bk, ws, r, "d_rep_nd", "Reported net debt", formulas=f_all(lambda y: f"{bk.local('d_borrow', y)}+{bk.local('d_cash', y)}"),
                 bold=True, total=True, comment="Matches the company's Note 44 (see Checks)")
    r += 1
    section(ws, r, "Debt-like items"); r += 1
    dl_first = r
    debt_like = [
        ("d_lease", "Lease liabilities", 1, "Debt-like", lambda y: f"{R('nc_lease', y)}+{R('cur_lease', y)}",
         "Fixed payments like a loan. Balance sheet"),
        ("d_capcred", "Capital creditors (unpaid for machines and buildings)", 1, "Debt-like",
         lambda y: f"{R('n_cap_cred_nc', y)}+{R('n_cap_cred_c', y)}",
         "Money owed for capex already in the asset base. Notes 22 and 27"),
        ("d_emp", "Employee provisions (gratuity, leave)", 1, "Debt-like", lambda y: f"{R('nc_prov', y)}+{R('cur_prov', y)}",
         "Owed to staff, mostly unfunded. Note 23"),
        ("d_tax", "Current tax payable", 1, "Debt-like", lambda y: R("cur_tax_liab", y), "Note 29"),
        ("d_epcg", "EPCG customs duty at risk (whole group)", 1, "Contingent",
         lambda y: f"{R('n_epcg_duty', y)}" if y == "FY26" else "0",
         "Rs 734.49m of duty becomes payable if the Rs 4.47bn export obligation isn't met by FY28-FY32. Exports are Rs 175m a year. RHP risk-factor table p57 (at 30 Jun 2026)"),
        ("d_epcg_int", "EPCG interest on top, if exports fall short", 0, "Worst case",
         lambda y: f"{R('n_epcg_interest', y)}" if y == "FY26" else "0",
         "Off by default: interest only bites if the obligation fails. Duty + interest = Rs 997.22m. RHP p57"),
        ("d_bb_adv", "Customer advance from Brainbees", 0, "Judgement", lambda y: R("n_rp_bb_advance", y),
         "Off by default: normal customer advance, already in working capital. Switch on if it is really funding from the parent"),
        ("d_grant_rec", "Less: government grants receivable", 0, "Cash-like",
         lambda y: f"-{R('n_grant_receivable', y)}",
         "Off by default: only cash-like if the state actually pays. Note 8"),
    ]
    for key, label, default, typ, expr, why in debt_like:
        ws.cell(row=r, column=1, value=label).font = F_BASE
        sw = ws.cell(row=r, column=2, value=default)
        sw.font = F_INPUT; sw.fill = FILL_KEY; sw.alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=3, value=typ).font = F_SUB
        for y in YEARS:
            c = ws[f"{YC[y]}{r}"]
            c.value = f"=$B{r}*({expr(y)})"
            c.number_format = NUM
            c.font = F_BASE
        ws.cell(row=r, column=7, value=why).font = F_SUB
        ws.cell(row=r, column=7).alignment = Alignment(wrap_text=True, vertical="top")
        bk.rows[key] = (ws.title, r)
        r += 1
    r = put_line(bk, ws, r, "d_dl_total", "Total debt-like items", formulas=f_all(lambda y: f"SUM({YC[y]}{dl_first}:{YC[y]}{r-1})"),
                 bold=True, total=True)
    r = put_line(bk, ws, r, "d_adj_nd", "Adjusted net debt", formulas=f_all(lambda y: f"{bk.local('d_rep_nd', y)}+{bk.local('d_dl_total', y)}"),
                 bold=True, total=True)
    r = put_line(bk, ws, r, "d_lev_rep", "  Reported net debt / reported EBITDA",
                 formulas=f_all(lambda y: f"{bk.local('d_rep_nd', y)}/{R('q_rep', y)}"), fmt=MULT)
    r = put_line(bk, ws, r, "d_lev_adj", "  Adjusted net debt / adjusted EBITDA",
                 formulas=f_all(lambda y: f"{bk.local('d_adj_nd', y)}/{R('q_adj', y)}"), fmt=MULT, bold=True)
    r = put_line(bk, ws, r, "d_bb_share", "  Share of borrowings owed to Brainbees",
                 formulas=f_all(lambda y: f"({R('n_bb_loan_nc', y)}+{R('n_bb_loan_c', y)})/{bk.local('d_borrow', y)}"), fmt=PCT)
    r += 1
    section(ws, r, "Memo items (not added to debt)"); r += 1
    r = put_line(bk, ws, r, "d_capcommit", "Capital commitments not yet provided for", formulas=f_all(lambda y: R("n_cap_commit", y)), kind="link",
                 comment="Future cash out for capex already signed. Note 48")
    r = put_line(bk, ws, r, "d_def_grant", "Deferred government grants on the balance sheet",
                 formulas=f_all(lambda y: f"{R('n_def_grant_nc', y)}+{R('n_def_grant_c', y)}"),
                 comment="Future grant income already received or accrued. Refundable if conditions are breached. Notes 24 and 28")
    r = put_line(bk, ws, r, "d_guarantee", "Corporate guarantee for a subsidiary", formulas=f_all(lambda y: R("n_corp_guarantee", y)), kind="link",
                 comment="The RHP (p388) says the loans it covers are already group borrowings, so it is not a separate contingent liability")

    # ---- Cash conversion ----
    ws = bk.sheet("Cash_Conversion", "Cash conversion: does profit turn into cash?",
                  "Operating cash flow after tax, compared with EBITDA. Capex and grant receipts sit in investing cash flow.")
    header(ws, 4)
    r = 5
    r = put_line(bk, ws, r, "c_rep", "Reported EBITDA", formulas=f_all(lambda y: R("q_rep", y)), kind="link")
    r = put_line(bk, ws, r, "c_adj", "Adjusted EBITDA", formulas=f_all(lambda y: R("q_adj", y)), kind="link")
    r = put_line(bk, ws, r, "c_wc", "Working capital movement (from cash flow)",
                 formulas=f_all(lambda y: f"{R('cf_cash_gen', y)}-{R('cf_op_before_wc', y)}"))
    r = put_line(bk, ws, r, "c_tax", "Tax paid", formulas=f_all(lambda y: R("cf_tax_paid", y)), kind="link")
    r = put_line(bk, ws, r, "c_cfo", "Operating cash flow", formulas=f_all(lambda y: R("cfo", y)), kind="link", bold=True, total=True)
    r = put_line(bk, ws, r, "c_conv_rep", "  Operating cash flow / reported EBITDA",
                 formulas=f_all(lambda y: f"{bk.local('c_cfo', y)}/{bk.local('c_rep', y)}"), fmt=PCT, bold=True)
    r = put_line(bk, ws, r, "c_conv_adj", "  Operating cash flow / adjusted EBITDA",
                 formulas=f_all(lambda y: f"{bk.local('c_cfo', y)}/{bk.local('c_adj', y)}"), fmt=PCT)
    r = put_line(bk, ws, r, "c_capex", "Capex", formulas=f_all(lambda y: R("capex", y)), kind="link")
    r = put_line(bk, ws, r, "c_fcf", "Free cash flow before grants", formulas=f_all(lambda y: f"{bk.local('c_cfo', y)}+{bk.local('c_capex', y)}"),
                 bold=True, total=True)
    r = put_line(bk, ws, r, "c_grants", "Government grants received in cash", formulas=f_all(lambda y: R("grant_receipt", y)), kind="link")
    r = put_line(bk, ws, r, "c_fcf_g", "Free cash flow after grants", formulas=f_all(lambda y: f"{bk.local('c_fcf', y)}+{bk.local('c_grants', y)}"),
                 bold=True, total=True)
    r = put_line(bk, ws, r, "c_grant_vs_income", "Grant cash received / grant income booked",
                 formulas=f_all(lambda y: f"{bk.local('c_grants', y)}/{R('n_grant_income', y)}"), fmt=MULT,
                 comment="Above 1x: cash ahead of income (capital grants are booked as income slowly)")

    # ---- Valuation ----
    ws = bk.sheet("Valuation", "Valuation cross-check: what you pay for reported vs adjusted profit",
                  "Yellow cells are inputs. FY26 numbers. The RHP says there are no listed peers with a comparable business (p175).",
                  widths=(52, 16, 16, 16, 16, 16, 60))
    r = 4
    inputs = [
        ("v_price", "IPO price per share (Rs, top of the Rs 105-111 band)", 111, '#,##0',
         "The RHP leaves the price blank. Band from the price-band announcement; the issue priced at Rs 111 and listed on 9 Dec 2026"),
        ("v_pre_shares", "Shares before the IPO", 244284747, '#,##0', "RHP p90 (shares outstanding before the Offer)"),
        ("v_fresh", "Fresh issue (Rs million, new money to the company)", 5000, NUM, "RHP cover page: up to Rs 5,000.00 million"),
        ("v_ofs", "Offer for sale (Rs million, goes to selling shareholders)", 3000, NUM,
         "RHP cover page: up to Rs 3,000.00 million (Brainbees and Anadya Bon Merchari LLP)"),
    ]
    for key, label, val, fmt, src in inputs:
        ws.cell(row=r, column=1, value=label).font = F_BASE
        c = ws.cell(row=r, column=2, value=val)
        c.font = F_INPUT; c.fill = FILL_KEY; c.number_format = fmt
        ws.cell(row=r, column=7, value=src).font = F_SUB
        bk.rows[key] = (ws.title, r)
        r += 1
    r += 1
    P = lambda k: f"$B${bk.rows[k][1]}"
    calc = [
        ("v_new_shares", "New shares issued", f"=ROUNDDOWN({P('v_fresh')}*1000000/{P('v_price')},0)", '#,##0'),
        ("v_post_shares", "Shares after the IPO", f"={P('v_pre_shares')}+B{r}", '#,##0'),
        ("v_mcap", "Market value after the IPO (Rs million)", f"={P('v_price')}*B{r+1}/1000000", NUM),
        ("v_nd_rep", "Reported net debt, FY26, less fresh issue cash", f"={R('d_rep_nd','FY26')}-{P('v_fresh')}", NUM),
        ("v_nd_adj", "Adjusted net debt, FY26, less fresh issue cash", f"={R('d_adj_nd','FY26')}-{P('v_fresh')}", NUM),
        ("v_ev_rep", "Enterprise value on reported net debt", f"=B{r+2}+B{r+3}", NUM),
        ("v_ev_adj", "Enterprise value on adjusted net debt", f"=B{r+2}+B{r+4}", NUM),
    ]
    for key, label, formula, fmt in calc:
        ws.cell(row=r, column=1, value=label).font = F_BASE
        c = ws.cell(row=r, column=2, value=formula)
        c.font = F_BASE; c.number_format = fmt
        bk.rows[key] = (ws.title, r)
        r += 1
    r += 1
    for i, lab in enumerate(["Multiple (FY26)", "Reported", "Adjusted", "Difference"], start=1):
        c = ws.cell(row=r, column=i, value=lab); c.font = F_HEAD; c.fill = FILL_HEAD
    r += 1
    mults = [
        ("v_ev_ebitda", "EV / EBITDA", f"=B{bk.rows['v_ev_rep'][1]}/{R('q_rep','FY26')}", f"=B{bk.rows['v_ev_adj'][1]}/{R('q_adj','FY26')}"),
        ("v_pe", "Price / earnings", f"=B{bk.rows['v_mcap'][1]}/{R('q_rep_pat','FY26')}", f"=B{bk.rows['v_mcap'][1]}/{R('q_adj_pat','FY26')}"),
        ("v_ev_sales", "EV / revenue", f"=B{bk.rows['v_ev_rep'][1]}/{R('rev','FY26')}", f"=B{bk.rows['v_ev_adj'][1]}/{R('rev','FY26')}"),
    ]
    for key, label, f_rep, f_adj in mults:
        ws.cell(row=r, column=1, value=label).font = F_BOLD
        for col, f in ((2, f_rep), (3, f_adj)):
            c = ws.cell(row=r, column=col, value=f); c.number_format = MULT; c.font = F_BASE
        c = ws.cell(row=r, column=4, value=f"=C{r}/B{r}-1"); c.number_format = PCT; c.font = F_BASE
        bk.rows[key] = (ws.title, r)
        r += 1
    ws.cell(row=r, column=1, value="Read it as: the 'Adjusted' column is what you really pay per rupee of repeatable profit.").font = F_SUB
    r += 2
    section(ws, r, "Sensitivity: EV / adjusted EBITDA across the price band", ncols=6); r += 1
    for i, lab in enumerate(["Price (Rs)", "Market value", "EV (adjusted)", "EV / reported EBITDA", "EV / adjusted EBITDA", "P/E adjusted"], start=1):
        c = ws.cell(row=r, column=i, value=lab); c.font = F_HEAD; c.fill = FILL_HEAD
    r += 1
    for price in (105, 107, 109, 111):
        c = ws.cell(row=r, column=1, value=price); c.font = F_INPUT; c.number_format = '#,##0'
        shares = f"({P('v_pre_shares')}+{P('v_fresh')}*1000000/A{r})"
        ws.cell(row=r, column=2, value=f"=A{r}*{shares}/1000000").number_format = NUM
        ws.cell(row=r, column=3, value=f"=B{r}+B{bk.rows['v_nd_adj'][1]}").number_format = NUM
        ws.cell(row=r, column=4, value=f"=(B{r}+B{bk.rows['v_nd_rep'][1]})/{R('q_rep','FY26')}").number_format = MULT
        ws.cell(row=r, column=5, value=f"=C{r}/{R('q_adj','FY26')}").number_format = MULT
        ws.cell(row=r, column=6, value=f"=B{r}/{R('q_adj_pat','FY26')}").number_format = MULT
        for col in range(2, 7):
            ws.cell(row=r, column=col).font = F_BASE
        r += 1
    r += 1
    section(ws, r, "Loose peers: listed Indian personal-care companies (not true comparables)", ncols=6); r += 1
    for i, lab in enumerate(["Company", "EV / EBITDA", "P/E", "Gross margin", "Why it is only a loose match"], start=1):
        c = ws.cell(row=r, column=i, value=lab); c.font = F_HEAD; c.fill = FILL_HEAD
    r += 1
    peer_first = r
    for name, ev, pe, gm, why in PEERS:
        ws.cell(row=r, column=1, value=name).font = F_INPUT
        for col, v, f in ((2, ev, MULT), (3, pe, MULT), (4, gm, PCT)):
            c = ws.cell(row=r, column=col, value=v); c.number_format = f; c.font = F_INPUT
        ws.cell(row=r, column=5, value=why).font = F_SUB
        r += 1
    ws.cell(row=r, column=1, value="Peer median").font = F_BOLD
    for col, L in ((2, "B"), (3, "C"), (4, "D")):
        c = ws.cell(row=r, column=col, value=f'=MEDIAN({L}{peer_first}:{L}{r-1})')
        c.number_format = PCT if col == 4 else MULT; c.font = F_BOLD
    ws.cell(row=r, column=7, value=PEER_SOURCE).font = F_SUB
    bk.rows["v_peer_median"] = (ws.title, r)
    r += 1
    ws.cell(row=r, column=1, value="Swara at the IPO price (adjusted)").font = F_BOLD
    for col, f in ((2, f"=C{bk.rows['v_ev_ebitda'][1]}"), (3, f"=C{bk.rows['v_pe'][1]}"), (4, f"={R('s_gm_pct','FY26')}")):
        c = ws.cell(row=r, column=col, value=f); c.number_format = PCT if col == 4 else MULT; c.font = F_LINK
    ws.cell(row=r, column=5, value=("Swara looks cheaper than the median, but it has roughly half the gross margin, real debt and "
                                    "a quarter of sales to its parent. The RHP says no listed company is comparable (p175)")).font = F_SUB
    r += 1
    ws.cell(row=r, column=1, value="Swara market price, 15 Dec 2026 (Rs)").font = F_BASE
    c = ws.cell(row=r, column=2, value=SWARA_PRICE_NOW); c.font = F_INPUT; c.number_format = '#,##0.00'
    ws.cell(row=r, column=5, value="Yahoo Finance (SWARA.NS), 15 Dec 2026: about 18% below the Rs 111 issue price. Type it into B4 to re-run every multiple").font = F_SUB
    bk.rows["v_price_now"] = (ws.title, r)
    bk.rows["v_peer_median"] = (ws.title, r)

    # ---- Flags ----
    ws = bk.sheet("Flags", "Red flags: rules that fire automatically",
                  "Each test compares a FY26 metric with a threshold you can change (yellow). RED means: dig deeper, not 'fraud'.",
                  widths=(54, 14, 14, 10, 70, 10, 10))
    for i, lab in enumerate(["Test", "FY26 value", "Threshold", "Flag", "Why it matters"], start=1):
        c = ws.cell(row=4, column=i, value=lab); c.font = F_HEAD; c.fill = FILL_HEAD
    r = 5
    flags = [
        ("Other income as % of profit before tax", f"={R('s_oi_pbt','FY26')}", 0.20, PCT, ">",
         "Profit that does not come from selling diapers"),
        ("Government grant income as % of profit before tax", f"={R('s_grant_pbt','FY26')}", 0.15, PCT, ">",
         "Subsidies end; customers' money doesn't"),
        ("Grant income booked with no cash received (Rs m)", f"={R('n_grant_unreceived','FY26')}", 0, NUM, ">",
         "Income recognised on an expectation, not a receipt"),
        ("Parent (Brainbees) as % of revenue", f"={R('v_bb_pct','FY26')}", 0.15, PCT, ">",
         "Pricing may not be arm's length; volume depends on one owner"),
        ("Top 3 customers as % of revenue", f"={R('v_top3_pct','FY26')}", 0.30, PCT, ">", "Losing one customer hurts a lot"),
        ("Operating cash flow / reported EBITDA", f"={R('c_conv_rep','FY26')}", 0.60, PCT, "<", "Profit not turning into cash"),
        ("Receivables over 6 months past due, % of gross", f"={R('w_over6','FY26')}", 0.10, PCT, ">", "Some may never be collected"),
        ("Increase in receivable days since FY24", f"={R('w_dso','FY26')}-{R('w_dso','FY24')}", 15, DAYS, ">",
         "Customers taking longer to pay, or sales pushed in"),
        ("Adjusted net debt / adjusted EBITDA", f"={R('d_lev_adj','FY26')}", 3, MULT, ">", "Leverage on repeatable profit"),
        ("Unfulfilled export obligation / annual exports", f"={R('n_export_oblig','FY26')}/{R('n_export','FY26')}", 10, MULT, ">",
         "Duty saved may have to be paid back with interest"),
        ("Growth in remuneration of a director's relative", f"={R('rp_udit_growth','FY26')}", 1.0, PCT, ">", "Pay that may not be at market rates"),
        ("Growth in revenue from unrelated customers", f"={R('v_nonrp_growth','FY26')}", 0.10, PCT, "<",
         "Shows whether the business grows without help from the family"),
        ("Increase in inventory days since FY24", f"={R('w_dio','FY26')}-{R('w_dio','FY24')}", 15, DAYS, ">",
         "Stock piling up can mean slowing sales or obsolete goods"),
        ("Fall in gross margin since FY24 (percentage points)", f"={R('s_gm_pct','FY24')}-{R('s_gm_pct','FY26')}", 0.03, PCT, ">",
         "Shrinking margin means rising input costs or price pressure"),
    ]
    first_flag = r
    for label, metric, thr, fmt, op, why in flags:
        ws.cell(row=r, column=1, value=label).font = F_BASE
        c = ws.cell(row=r, column=2, value=metric); c.number_format = fmt; c.font = F_LINK
        t = ws.cell(row=r, column=3, value=thr); t.number_format = fmt; t.font = F_INPUT; t.fill = FILL_KEY
        f = ws.cell(row=r, column=4, value=f'=IF(B{r}{op}C{r},"RED","OK")'); f.font = F_BOLD
        f.alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=5, value=why).font = F_SUB
        r += 1
    ws.cell(row=r, column=1, value="Number of red flags").font = F_BOLD
    ws.cell(row=r, column=4, value=f'=COUNTIF(D{first_flag}:D{r-1},"RED")').font = F_BOLD
    bk.rows["f_count"] = (ws.title, r)
    bk.rows["f_total"] = (ws.title, r)
    ws.conditional_formatting.add(
        f"D{first_flag}:D{r-1}",
        __import__("openpyxl").formatting.rule.CellIsRule(operator="equal", formula=['"RED"'],
                                                           fill=PatternFill("solid", fgColor="FDE2E1"),
                                                           font=Font(name=FONT, bold=True, color="B42318")))

    # ---- Q1 FY27 stub period (RHP only) ----
    ws = bk.sheet("Q1_FY27", "Latest quarter: three months to 30 June 2026 (from the RHP)",
                  "The final prospectus added this quarter. Blue = typed from the extractor's Q1 FY27 column. "
                  "Column E is the full FY26 year for comparison: compare margins and ratios, not amounts.")
    header(ws, 4, ("Line item", "Note", "PDF page", "Q1 FY27", "FY26 (year)", "", "Comment"))
    Q = lambda df, label, nth=0: float(df[df["line_item"].str.lower() == label.lower()].iloc[nth]["Q1FY27"])

    def q1_line(key, label, q_value, fy_formula, fmt=NUM, page="", bold=False, total=False, comment="", q_is_formula=False):
        nonlocal r
        ws.cell(row=r, column=1, value=label).font = F_BOLD if bold else F_BASE
        if page != "":
            ws.cell(row=r, column=3, value=page).alignment = Alignment(horizontal="center")
        c = ws.cell(row=r, column=4, value=q_value)
        c.font = Font(name=FONT, size=10, color="000000" if q_is_formula else "0000FF", bold=bold)
        c.number_format = fmt
        if fy_formula is not None:
            e = ws.cell(row=r, column=5, value=fy_formula)
            e.font = Font(name=FONT, size=10, color="008000", bold=bold)
            e.number_format = fmt
        if comment:
            ws.cell(row=r, column=7, value=comment).font = F_SUB
        if total:
            for col in range(1, 8):
                ws.cell(row=r, column=col).border = B_TOP
                ws.cell(row=r, column=col).fill = FILL_TOTAL
        bk.rows[key] = (ws.title, r)
        r += 1
        return r - 1

    r = 5
    L = lambda k: f"D{bk.rows[k][1]}"
    section(ws, r, "Profit and loss"); r += 1
    q1_line("q1_rev", "Revenue from operations", Q(pl, "Revenue from operations"), f"={R('rev','FY26')}", page=362)
    q1_line("q1_cogs", "Cost of goods sold",
            -(Q(pl, "Cost of materials consumed") + Q(pl, "Purchase of stock-in-trade") +
              Q(pl, "Changes in inventories of finished goods, stock-in-trade and work-in-progress")),
            f"={R('s_cogs','FY26')}", page=362)
    q1_line("q1_emp", "Employee costs (incl. share-based pay)",
            -(Q(pl, "(i) Employee benefit expense") + Q(pl, "(ii) Share based payment expense")), f"={R('s_emp','FY26')}", page=362)
    q1_line("q1_oth", "Other expenses", -Q(pl, "Other expenses"), f"={R('s_oth','FY26')}", page=362)
    q1_line("q1_op", "Operating EBITDA (before other income)", f"={L('q1_rev')}+{L('q1_cogs')}+{L('q1_emp')}+{L('q1_oth')}",
            f"={R('s_op_ebitda','FY26')}", bold=True, total=True, q_is_formula=True)
    q1_line("q1_op_m", "  Operating EBITDA margin", f"={L('q1_op')}/{L('q1_rev')}", f"={R('s_op_margin','FY26')}", fmt=PCT,
            q_is_formula=True, comment="18.3% in FY24, 15.5% in FY25, 12.4% in FY26: still falling")
    q1_line("q1_oi", "Other income", Q(pl, "Other income"), f"={R('oi','FY26')}", page=362)
    q1_line("q1_grant", "  of which government grants", Q1_FY27["q1_grant_income"][3], f"={R('n_grant_income','FY26')}",
            page=Q1_FY27["q1_grant_income"][2], comment="RHP grant table by scheme (TUFS, PLI, MPIDC)")
    q1_line("q1_rep", "Reported EBITDA (company definition)", f"={L('q1_op')}+{L('q1_oi')}", f"={R('s_rep_ebitda','FY26')}",
            bold=True, total=True, q_is_formula=True)
    q1_line("q1_rep_m", "  Reported EBITDA margin", f"={L('q1_rep')}/{L('q1_rev')}", f"={R('s_rep_margin','FY26')}", fmt=PCT, q_is_formula=True)
    q1_line("q1_dep", "Depreciation and amortisation", -Q(pl, "Depreciation and amortisation expenses"), f"={R('s_dep','FY26')}", page=362)
    q1_line("q1_fin", "Finance costs", -Q(pl, "Finance costs"), f"={R('s_fin','FY26')}", page=362)
    q1_line("q1_pbt", "Profit before tax", f"={L('q1_rep')}+{L('q1_dep')}+{L('q1_fin')}", f"={R('s_pbt','FY26')}",
            bold=True, total=True, q_is_formula=True)
    q1_line("q1_pbt_filed", "  Check: minus filed profit before tax", f"={L('q1_pbt')}-{Q(pl, 'Profit before tax')}", None,
            q_is_formula=True, comment="Should be zero")
    q1_line("q1_oi_pbt", "Other income as % of profit before tax", f"={L('q1_oi')}/{L('q1_pbt')}", f"={R('s_oi_pbt','FY26')}",
            fmt=PCT, bold=True, q_is_formula=True, comment="14% in FY24, 40% in FY26, now above half")
    q1_line("q1_grant_pbt", "Government grants as % of profit before tax", f"={L('q1_grant')}/{L('q1_pbt')}",
            f"={R('s_grant_pbt','FY26')}", fmt=PCT, q_is_formula=True)
    section(ws, r, "Cash"); r += 1
    q1_line("q1_cfo", "Operating cash flow", Q(cf, "Net cash flows generated from operating activities (A)"), f"={R('cfo','FY26')}", page=363)
    q1_line("q1_conv", "  Operating cash flow / reported EBITDA", f"={L('q1_cfo')}/{L('q1_rep')}", f"={R('c_conv_rep','FY26')}",
            fmt=PCT, q_is_formula=True)
    q1_line("q1_mpidc", "MPIDC grant cash received by 30 June 2026", Q1_FY27["q1_mpidc_received"][3], None,
            page=Q1_FY27["q1_mpidc_received"][2], comment="Against Rs 139.81m booked as income in FY26 with no cash at the time")
    section(ws, r, "Balance sheet at 30 June 2026"); r += 1
    q1_line("q1_ar", "Trade receivables", Q(bs, "(i) Trade receivables"), f"={R('receivables','FY26')}", page=361)
    q1_line("q1_inv", "Inventories", Q(bs, "Inventories"), f"={R('inventories','FY26')}", page=361)
    q1_line("q1_ap", "Trade payables",
            -(Q(bs, "total outstanding dues of micro enterprises and small enterprises") +
              Q(bs, "total outstanding dues of creditors other than micro enterprises and small enterprises")),
            f"=-({R('ap_msme','FY26')}+{R('ap_other','FY26')})", page=361)
    q1_line("q1_twc", "Receivables + inventories - payables", f"={L('q1_ar')}+{L('q1_inv')}+{L('q1_ap')}",
            None, bold=True, total=True, q_is_formula=True)
    ws.cell(row=bk.rows["q1_twc"][1], column=5, value=f"=E{bk.rows['q1_ar'][1]}+E{bk.rows['q1_inv'][1]}+E{bk.rows['q1_ap'][1]}")
    q1_line("q1_twc_pct", "  % of revenue (Q1 x 4 for the quarter)", f"={L('q1_twc')}/({L('q1_rev')}*4)",
            f"=E{bk.rows['q1_twc'][1]}/E{bk.rows['q1_rev'][1]}", fmt=PCT, q_is_formula=True,
            comment="Customer advances are left out here because the quarter's note isn't captured")
    q1_line("q1_borrow", "Borrowings", Q(bs, "(i) Borrowings", 0) + Q(bs, "(i) Borrowings", 1),
            f"={R('nc_borrow','FY26')}+{R('cur_borrow','FY26')}", page=361)
    q1_line("q1_cash", "Less: cash and other bank balances",
            -(Q(bs, "(ii) Cash and cash equivalents") + Q(bs, "(iii) Bank balances other than (ii) above")),
            f"=-({R('cash','FY26')}+{R('other_bank','FY26')})", page=361)
    q1_line("q1_nd", "Reported net debt", f"={L('q1_borrow')}+{L('q1_cash')}", f"={R('d_rep_nd','FY26')}",
            bold=True, total=True, q_is_formula=True)
    q1_line("q1_epcg", "Unfulfilled EPCG export obligation", Q1_FY27["q1_epcg_oblig"][3], f"={R('n_export_oblig','FY26')}",
            page=Q1_FY27["q1_epcg_oblig"][2])

    # the NWC tab was built first: point its sense-check row at the Q1 tab now
    nwc_row = bk.rows["w_q1_pct"][1]
    bk.wb["NWC"][f"F{nwc_row}"] = f"=Q1_FY27!D{bk.rows['q1_twc_pct'][1]}"

    # ---- Management questions ----
    ws = bk.sheet("Mgmt_Questions", "Questions for management",
                  "What an FDD team would ask before signing off. Each links to the tab with the numbers.",
                  widths=(5, 90, 22, 10, 10, 10, 10))
    qs = [
        ("Of the Rs 381m FY26 grant income, how much was received in cash? Rs 139.8m of MPIDC grant was booked with nothing received by March; Rs 84.5m arrived by June. When does the rest arrive?", "QoE_Bridge"),
        ("Is the PLI incentive performance-linked each year? What targets apply after FY26 and when does it end?", "QoE_Bridge"),
        ("Other income was 56% of profit before tax in Q1 FY27 (40% in FY26). What will operating margin look like once grants taper?", "Q1_FY27"),
        ("How are prices to Brainbees set? Please share the supply agreement and a price comparison with unrelated customers.", "Related_Parties"),
        ("Why did sales to M/s K.A. Enterprises (director's firm) jump from Rs 86m to Rs 314m in FY26?", "Related_Parties"),
        ("Why did remuneration to Udit Alok Birla rise from Rs 11m to Rs 48m, and what is his role?", "Related_Parties"),
        ("What is the rent from Brainbees for, and will it continue after the IPO?", "QoE_Bridge"),
        ("Please give FY25 and FY26 monthly P&L and balance sheets for K.A. Enterprises (Hygiene) so we can build a full pro forma.", "Revenue"),
        ("How will the Rs 4.47bn EPCG export obligation be met when exports are Rs 175m a year? Rs 997m of duty and interest is at stake (RHP p57).", "Net_Debt"),
        ("Between the DRHP and the RHP, FY26 operating cash flow moved from Rs 185m to Rs 749m because capital advances were reclassified to investing. What drove the change, and who signed it off?", "Cash_Conversion"),
        ("The FY26 top-customer figure changed from Rs 4,599m (DRHP) to Rs 5,934m (RHP). Which customers are included now?", "Revenue"),
        ("Please give month-end working capital for 24 months so we can set a normal level.", "NWC"),
        ("Which receivables are over 6 months past due, from whom, and why is the provision only Rs 7.8m?", "NWC"),
        ("Will the Brainbees loans (Rs 950m at 8%) be repaid from IPO proceeds, and is the Rs 450m 'on demand' tranche likely to be called?", "Net_Debt"),
        ("Why did discounts rise from 2.3% of contracted price in FY24 to about 4% in FY25-FY26?", "Revenue"),
    ]
    for i, lab in enumerate(["#", "Question", "See tab"], start=1):
        c = ws.cell(row=4, column=i, value=lab); c.font = F_HEAD; c.fill = FILL_HEAD
    r = 5
    for i, (q, tab) in enumerate(qs, start=1):
        ws.cell(row=r, column=1, value=i).font = F_BASE
        c = ws.cell(row=r, column=2, value=q); c.font = F_BASE; c.alignment = Alignment(wrap_text=True, vertical="top")
        l = ws.cell(row=r, column=3, value=tab)
        l.hyperlink = f"#{tab}!A1"; l.font = Font(name=FONT, size=10, color="1D4ED8", underline="single")
        ws.row_dimensions[r].height = 30
        r += 1

    # ---- Checks ----
    ws = bk.sheet("Checks", "Checks: do the numbers tie?",
                  "Each check should be zero (within 0.1). If one isn't, the extraction or a formula is wrong, not the company.")
    header(ws, 4, ("Check", "", "", "FY24", "FY25", "FY26", "What it proves"))
    r = 5
    checks = [
        ("Assets minus (equity + liabilities)", lambda y: f"{R('total_assets', y)}-{R('total_eq_liab', y)}", "The balance sheet balances"),
        ("Sum of asset lines minus total assets",
         lambda y: f"SUM(Src_BS!{YC[y]}{bk.rows['ppe'][1]}:{YC[y]}{bk.rows['nc_other'][1]})+SUM(Src_BS!{YC[y]}{bk.rows['inventories'][1]}:{YC[y]}{bk.rows['other_cur_assets'][1]})-{R('total_assets', y)}",
         "No asset line was missed by the extractor"),
        ("Sum of liability lines minus total liabilities",
         lambda y: f"SUM(Src_BS!{YC[y]}{bk.rows['nc_borrow'][1]}:{YC[y]}{bk.rows['nc_other_liab'][1]})+SUM(Src_BS!{YC[y]}{bk.rows['cur_borrow'][1]}:{YC[y]}{bk.rows['cur_tax_liab'][1]})-{R('total_liab', y)}",
         "No liability line was missed"),
        ("Rebuilt profit before tax minus filed", lambda y: f"{R('s_pbt', y)}-{R('pbt', y)}", "The P&L summary rebuilds the filed P&L"),
        ("Rebuilt EBITDA minus company KPI", lambda y: f"{R('s_rep_ebitda', y)}-{R('n_company_ebitda', y)}", "Our reported EBITDA = the company's"),
        ("Other income note total minus P&L", lambda y: f"{R('n_oi_total', y)}-{R('oi', y)}", "Note 31 ties to the P&L"),
        ("Other income lines minus note total",
         lambda y: "+".join(R(k, y) for k in ["n_int_fd", "n_int_secdep", "n_int_taxref", "n_int_rploan", "n_int_subsidy",
                                               "n_insurance", "n_fx_gain", "n_grant_income", "n_written_back",
                                               "n_rent_income", "n_misc_income"]) + f"-{R('n_oi_total', y)}",
         "Every other income line is captured"),
        ("Revenue note minus P&L",
         lambda y: f"{R('n_sale_products', y)}+{R('n_other_services', y)}+{R('n_other_op_rev', y)}-{R('rev', y)}", "Note 30 ties"),
        ("Borrowing notes minus balance sheet borrowings",
         lambda y: f"{R('d_borrow', y)}-{R('nc_borrow', y)}-{R('cur_borrow', y)}", "Notes 21 and 25 tie"),
        ("Our net debt minus company's net debt", lambda y: f"{R('d_rep_nd', y)}-{R('n_company_net_debt', y)}", "Same definition as Note 44"),
        ("Cash flow closing cash minus balance sheet cash", lambda y: f"{R('closing_cash', y)}-{R('cash', y)}", "Cash flow ties"),
        ("Cash flow PBT minus P&L PBT", lambda y: f"{R('cf_pbt', y)}-{R('pbt', y)}", "Cash flow starts from the right profit"),
        ("Grant income in cash flow plus note", lambda y: f"{R('cf_grant_income', y)}+{R('n_grant_income', y)}", "Grant income ties"),
    ]
    first_chk = r
    for label, expr, why in checks:
        r = put_line(bk, ws, r, None, label, formulas=f_all(expr), comment=why)
    ws.cell(row=r, column=1, value="Overall").font = F_BOLD
    c = ws.cell(row=r, column=6, value=f'=IF(SUMPRODUCT(ABS(D{first_chk}:F{r-1}))<0.5,"ALL PASS","CHECK FAILS")')
    c.font = F_BOLD
    bk.rows["chk_status"] = (ws.title, r)

    # ---- Dashboard ----
    ws = dash
    header(ws, 4, ("Metric", "", "", "FY24", "FY25", "FY26", "What it tells you"))
    r = 5
    dash_lines = [
        ("Revenue", "s_rev", NUM, "Sales of diapers and other products"),
        ("  Growth", "s_growth", PCT, ""),
        ("Reported EBITDA (company)", "q_rep", NUM, "Includes other income such as grants and rent"),
        ("Adjusted EBITDA (ours)", "q_adj", NUM, "What the business earns from operations, with the switches as set"),
        ("  Adjusted as % of reported", "q_gap_pct", PCT, "Share of headline EBITDA that survives scrutiny"),
        ("Reported EBITDA margin", "q_rep_margin", PCT, ""),
        ("Adjusted EBITDA margin", "q_adj_margin", PCT, ""),
        ("Other income as % of profit before tax", "s_oi_pbt", PCT, ""),
        ("Related-party sales as % of revenue", "v_rp_pct", PCT, "Mostly Brainbees, the parent"),
        ("Operating cash flow / reported EBITDA", "c_conv_rep", PCT, "Below ~60% means profit is not becoming cash"),
        ("Cash conversion cycle", "w_ccc", DAYS, ""),
        ("Reported net debt", "d_rep_nd", NUM, ""),
        ("Adjusted net debt", "d_adj_nd", NUM, "Adds debt-like items"),
        ("Adjusted net debt / adjusted EBITDA", "d_lev_adj", MULT, ""),
    ]
    for label, key, fmt, why in dash_lines:
        r = put_line(bk, ws, r, "dash_" + key, label, formulas=f_all(lambda y, key=key: R(key, y)) if key != "s_growth" else
                     {"FY24": None, "FY25": f"={R(key,'FY25')}", "FY26": f"={R(key,'FY26')}"},
                     fmt=fmt, kind="link", comment=why, bold=key in ("q_adj",))
    r += 1
    section(ws, r, "At the IPO price (FY26)"); r += 1
    for label, key, col, fmt in [("IPO price (Rs)", "v_price", "B", '#,##0'), ("Market value after IPO", "v_mcap", "B", NUM),
                                 ("EV / reported EBITDA", "v_ev_ebitda", "B", MULT), ("EV / adjusted EBITDA", "v_ev_ebitda", "C", MULT),
                                 ("P/E reported", "v_pe", "B", MULT), ("P/E adjusted", "v_pe", "C", MULT)]:
        ws.cell(row=r, column=1, value=label).font = F_BASE
        c = ws.cell(row=r, column=6, value=f"={R(key, col=col)}"); c.number_format = fmt; c.font = F_LINK
        bk.rows["dash2_" + key + col] = (ws.title, r)
        r += 1
    r += 1
    ws.cell(row=r, column=1, value="Red flags firing").font = F_BOLD
    c = ws.cell(row=r, column=6, value=f"={R('f_count', col='D')}"); c.font = F_BOLD
    r += 1
    ws.cell(row=r, column=1, value="Tie-out checks").font = F_BOLD
    c = ws.cell(row=r, column=6, value=f"={R('chk_status', col='F')}"); c.font = F_BOLD
    r += 2
    # chart: reported vs adjusted EBITDA
    chart = BarChart()
    chart.type = "col"
    chart.title = "Reported vs adjusted EBITDA (Rs million)"
    chart.y_axis.title = "Rs million"
    rep_row, adj_row = bk.rows["dash_q_rep"][1], bk.rows["dash_q_adj"][1]
    for row_i in (rep_row, adj_row):
        data = Reference(ws, min_col=3, max_col=6, min_row=row_i)
        chart.add_data(data, from_rows=True, titles_from_data=False)
    chart.series[0].tx = None
    from openpyxl.chart.series import SeriesLabel
    chart.series[0].tx = SeriesLabel(v="Reported (company)")
    chart.series[1].tx = SeriesLabel(v="Adjusted (ours)")
    # data columns C..F include blank C; use D..F instead
    chart.series[0].val.numRef.f = f"Dashboard!$D${rep_row}:$F${rep_row}"
    chart.series[1].val.numRef.f = f"Dashboard!$D${adj_row}:$F${adj_row}"
    cats = Reference(ws, min_col=4, max_col=6, min_row=4)
    chart.set_categories(cats)
    chart.roundedCorners = False
    chart.legend.overlay = False
    chart.title.overlay = False
    chart.y_axis.title.overlay = False
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.height, chart.width = 7.5, 16
    ws.add_chart(chart, f"A{r}")

    # ---- Cover ----
    ws = cover
    rows = [
        ("Company", "Swara Baby Products Limited (diapers and baby hygiene; parent: Brainbees Solutions, FirstCry)"),
        ("Source", f"Red Herring Prospectus, 26 November 2026: {SOURCE_URL}"),
        ("Earlier draft", "Built first on the July 2026 DRHP; output/drhp_vs_rhp_comparison.txt lists every number the RHP changed"),
        ("Units", "Rs million unless stated (1 crore = 10 million). FY26 = 1 April 2025 to 31 March 2026"),
        ("Question", "How much of Swara's reported profit is real, repeatable operating profit?"),
        ("", ""),
        ("Colour code", ""),
        ("  Blue text", "Typed from the filing, or an assumption you can change"),
        ("  Black text", "Formula on this tab"),
        ("  Green text", "Formula that links to another tab"),
        ("  Yellow fill", "Judgement calls and switches: change these to test your view"),
        ("", ""),
        ("How to use it", "1) Flip switches on QoE_Bridge and Net_Debt. 2) Change the price on Valuation. 3) Watch Dashboard and Flags."),
        ("", ""),
    ]
    r = 4
    for a, b in rows:
        ws.cell(row=r, column=1, value=a).font = F_BOLD if a and not a.startswith("  ") else F_BASE
        ws.cell(row=r, column=2, value=b).font = F_BASE
        r += 1
    ws["A11"].font = Font(name=FONT, size=10, color="0000FF")
    ws["A12"].font = Font(name=FONT, size=10, color="000000")
    ws["A13"].font = Font(name=FONT, size=10, color="008000")
    ws["A14"].fill = FILL_KEY
    for i, lab in enumerate(["Tab", "What it does"], start=1):
        c = ws.cell(row=r, column=i, value=lab); c.font = F_HEAD; c.fill = FILL_HEAD
    r += 1
    tabs = [
        ("Dashboard", "The answer on one page: reported vs adjusted EBITDA, cash, debt, valuation, flags"),
        ("Src_PL / Src_BS / Src_CF", "The three statements exactly as filed (from the Python extractor), with page numbers"),
        ("Src_Notes", "Detail from the notes: other income, grants, related parties, borrowings, commitments"),
        ("PL_Summary", "P&L rebuilt to separate operating profit from other income"),
        ("Revenue", "Product mix, discounts, customer concentration, related-party sales, pro forma"),
        ("Related_Parties", "Everything flowing between Swara and the Brainbees / Birla family entities"),
        ("QoE_Bridge", "The heart: reported EBITDA, each adjustment with a switch, adjusted EBITDA"),
        ("NWC", "Working capital, days, receivable quality and a normalised level"),
        ("Net_Debt", "Borrowings, cash and debt-like items, with switches"),
        ("Cash_Conversion", "Does profit become cash? Capex and grant cash"),
        ("Valuation", "Multiples at the IPO price on reported vs adjusted numbers, and a loose peer set"),
        ("Q1_FY27", "The latest quarter (to 30 June 2026), added in the final prospectus"),
        ("Flags", "Automatic red-flag rules with thresholds you can change"),
        ("Mgmt_Questions", "What you would ask management before signing off"),
        ("Checks", "Tie-outs that prove the numbers are captured correctly"),
    ]
    for t, d in tabs:
        link_name = t.split(" ")[0]
        c = ws.cell(row=r, column=1, value=t)
        c.hyperlink = f"#{link_name}!A1"
        c.font = Font(name=FONT, size=10, color="1D4ED8", underline="single")
        ws.cell(row=r, column=2, value=d).font = F_BASE
        r += 1

    # order tabs
    order = ["Cover", "Dashboard", "QoE_Bridge", "PL_Summary", "Revenue", "Related_Parties", "NWC", "Net_Debt",
             "Cash_Conversion", "Valuation", "Q1_FY27", "Flags", "Mgmt_Questions", "Checks", "Src_PL", "Src_BS", "Src_CF", "Src_Notes"]
    bk.wb._sheets = [bk.wb[n] for n in order]
    for n in ("Src_PL", "Src_BS", "Src_CF", "Src_Notes"):
        bk.wb[n].sheet_properties.tabColor = "9CA3AF"
    for n in ("Dashboard", "QoE_Bridge"):
        bk.wb[n].sheet_properties.tabColor = "1F3A5F"
    DATABOOK.parent.mkdir(parents=True, exist_ok=True)
    bk.wb.save(DATABOOK)
    print(f"Saved {DATABOOK}")


if __name__ == "__main__":
    build()
