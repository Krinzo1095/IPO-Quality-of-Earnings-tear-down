"""
QoE analytics: turns the extracted statements and the hand-captured notes into
metrics, adjustments and red flags, and writes one JSON file for the website.

Run from the project folder, after the extractor:
    python analytics/qoe.py

It mirrors the Excel databook. tests/test_qoe.py checks the two agree.
"""
import json
import sys
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "extractor"))
from filing_notes import DRHP_URL, as_dict  # noqa: E402

OUT = ROOT / "output"
SITE_DATA = ROOT / "web" / "public" / "data" / "swara.json"
YEARS = ["FY24", "FY25", "FY26"]

IPO = {"price_low": 105, "price_high": 111, "pre_issue_shares": 244_284_747,
       "fresh_issue_m": 5000.0, "ofs_m": 3000.0, "tax_rate": 0.2517}


class Line(dict):
    """Year -> value, with element-wise arithmetic so formulas read like the spreadsheet."""

    def _op(self, other, f):
        if isinstance(other, dict):
            return Line({y: f(self[y], other[y]) for y in YEARS})
        return Line({y: f(self[y], other) for y in YEARS})

    def __add__(self, o): return self._op(o, lambda a, b: a + b)
    def __radd__(self, o): return self.__add__(o)
    def __sub__(self, o): return self._op(o, lambda a, b: a - b)
    def __mul__(self, o): return self._op(o, lambda a, b: a * b)
    def __truediv__(self, o): return self._op(o, lambda a, b: a / b if b else None)
    def __neg__(self): return Line({y: -self[y] for y in YEARS})

    def rounded(self, nd=2):
        return {y: (None if v is None else round(v, nd)) for y, v in self.items()}


def zero():
    return Line({y: 0.0 for y in YEARS})


def load_statement(name):
    df = pd.read_csv(OUT / f"{name}.csv")
    return df


def line(df, label, nth=0):
    hit = df[df["line_item"].str.lower() == label.lower()]
    if len(hit) <= nth:
        raise KeyError(label)
    row = hit.iloc[nth]
    return Line({y: float(row[y]) for y in YEARS})


def build():
    pl, bs, cf = (load_statement(n) for n in ("profit_and_loss", "balance_sheet", "cash_flow"))
    notes = as_dict()
    N = lambda k: Line({y: (notes[k]["values"][y] or 0.0) for y in YEARS})

    # ---------- P&L in analysis format ----------
    rev = line(pl, "Revenue from operations")
    cogs = line(pl, "Cost of materials consumed") + line(pl, "Purchase of stock-in-trade") + \
        line(pl, "Changes in inventories of finished goods, stock-in-trade and work-in-progress")
    emp = line(pl, "(i) Employee benefit expense") + line(pl, "(ii) Share based payment expense")
    oth = line(pl, "Other expenses")
    op_ebitda = rev - cogs - emp - oth
    oi = line(pl, "Other income")
    rep_ebitda = op_ebitda + oi
    dep, fin = line(pl, "Depreciation and amortisation expenses"), line(pl, "Finance costs")
    pbt = rep_ebitda - dep - fin
    pat = line(pl, "Profit for the year")
    assert all(abs(pbt[y] - line(pl, "Profit before tax")[y]) < 0.05 for y in YEARS), "P&L rebuild does not tie"
    assert all(abs(rep_ebitda[y] - N("n_company_ebitda")[y]) < 0.05 for y in YEARS), "EBITDA does not match company KPI"

    # ---------- QoE adjustments (negative = reduces EBITDA) ----------
    fy26_only = lambda v: Line({"FY24": 0.0, "FY25": 0.0, "FY26": v})
    adjustments = [
        dict(key="interest", label="Interest income", type="Non-operating", on=True, page=365,
             values=-(N("n_int_fd") + N("n_int_secdep") + N("n_int_taxref") + N("n_int_rploan")),
             why="Finance income belongs below EBITDA, next to finance costs.",
             kid="Money the bank paid Swara for keeping cash there. Nice, but it isn't from selling diapers."),
        dict(key="subsidy_interest", label="Interest on subsidy (earlier period)", type="Out of period", on=True, page=392,
             values=-N("n_int_subsidy"),
             why="Note 55 says the FY26 amount relates to the previous period.",
             kid="Last year's pocket money that arrived late. It shouldn't count as this year's earnings."),
        dict(key="grant_unreceived", label="Grant booked with no cash received", type="Non-cash, at risk", on=True, page=392,
             values=-N("n_grant_unreceived"),
             why="Rs 139.8m booked as income in FY26 though no amount of the Rs 591.5m sanction had been received.",
             kid="Writing down a gift as 'received' when it hasn't arrived yet."),
        dict(key="grant_pli", label="PLI incentive amortised", type="Government support", on=True, page=392,
             values=-N("n_grant_pli"),
             why="Time-limited production incentive tied to targets. Some buyers keep it as operating; switch it off to do that.",
             kid="A reward from the government for making lots of diapers. It stops after a few years."),
        dict(key="grant_other", label="Other government grant income", type="Government support", on=True, page=365,
             values=-(N("n_grant_income") - N("n_grant_unreceived") - N("n_grant_pli")),
             why="Mostly state capital subsidies spread over the life of the machines. Not cash from customers.",
             kid="Help from the state to buy machines, counted a little each year. Customers didn't pay it."),
        dict(key="rent", label="Rental income from Brainbees", type="Non-core, related party", on=True, page=365,
             values=-N("n_rent_income"),
             why="Rent from the parent company is not part of making and selling diapers.",
             kid="Swara rented space to its own parent. That's rent, not lemonade sales."),
        dict(key="fx", label="Foreign exchange gains and losses", type="Judgement", on=False, page=367,
             values=-N("n_fx_gain") + N("n_fx_loss"),
             why="Off by default: about 40% of purchases are imported, so currency moves are part of the business.",
             kid="Prices change when you buy from other countries. Since Swara buys a lot abroad, we keep this in."),
        dict(key="one_offs", label="Other one-off income", type="Non-recurring", on=True, page=365,
             values=-(N("n_insurance") + N("n_written_back") + N("n_misc_income")),
             why="Insurance claims, write-backs and miscellaneous items that don't repeat.",
             kid="Coins found under the sofa. Nice, but don't expect them every year."),
        dict(key="esop", label="Add back share-based pay", type="Non-cash", on=False, page=366,
             values=line(pl, "(ii) Share based payment expense"),
             why="Off by default to stay conservative: staff cost is real even if the parent pays it.",
             kid="Workers were paid partly in shares. It's still pay, so we leave it in."),
        dict(key="proforma_ka", label="Pro forma: full year of K.A. Enterprises", type="Pro forma", on=False, page=388,
             values=fy26_only(N("n_ka_pf_pbt")["FY26"]),
             why="Off by default: the filing gives profit before tax, not EBITDA, so this is only a proxy.",
             kid="Swara bought another stand in December. This guesses what a full year together would look like."),
    ]
    total_adj = zero()
    for a in adjustments:
        if a["on"]:
            total_adj = total_adj + a["values"]
    adj_ebitda = rep_ebitda + total_adj
    adj_pat = pat + total_adj * (1 - IPO["tax_rate"])

    # ---------- Net debt ----------
    borrow_keys = ["n_term_loans", "n_vehicle_nc", "n_bb_loan_nc", "n_cc", "n_od", "n_wcdl", "n_vehicle_c",
                   "n_cmltd", "n_int_accr_bank", "n_bb_loan_c", "n_int_accr_rp"]
    borrowings = sum((N(k) for k in borrow_keys), zero())
    cash = line(bs, "(ii) Cash and cash equivalents") + line(bs, "(iii) Bank balances other than (ii) above")
    rep_nd = borrowings - cash
    assert all(abs(rep_nd[y] - N("n_company_net_debt")[y]) < 0.05 for y in YEARS), "Net debt does not match Note 44"
    debt_like = [
        dict(key="leases", label="Lease liabilities", on=True,
             values=line(bs, "(ii) Lease liabilities", 0) + line(bs, "(ii) Lease liabilities", 1),
             why="Fixed payments, like a loan."),
        dict(key="capex_creditors", label="Unpaid capex creditors", on=True,
             values=N("n_cap_cred_nc") + N("n_cap_cred_c"), why="Owed for machines already in use."),
        dict(key="employee", label="Employee provisions", on=True,
             values=line(bs, "Provisions", 0) + line(bs, "Provisions", 1), why="Gratuity and leave owed to staff."),
        dict(key="tax", label="Current tax payable", on=True, values=line(bs, "Current tax liability (net)"),
             why="Tax due to the government."),
        dict(key="epcg", label="EPCG customs duty at risk", on=True, values=fy26_only(N("n_epcg_duty")["FY26"]),
             why="Rs 239.7m duty saved must be repaid if a Rs 4.5bn export obligation isn't met. Exports are Rs 175m a year."),
        dict(key="grant_receivable", label="Less: grants receivable", on=False, values=-N("n_grant_receivable"),
             why="Only cash-like if the state actually pays."),
    ]
    adj_nd = rep_nd + sum((d["values"] for d in debt_like if d["on"]), zero())

    # ---------- Working capital and cash ----------
    ar, inv = line(bs, "(i) Trade receivables"), line(bs, "Inventories")
    ap = line(bs, "total outstanding dues of micro enterprises and small enterprises") + \
        line(bs, "total outstanding dues of creditors other than micro enterprises and small")
    adv = N("n_rev_advance")
    nwc = ar + inv - ap - adv
    dso, dio, dpo = ar / rev * 365, inv / cogs * 365, ap / cogs * 365
    cfo = line(cf, "Net cash flows generated from operating activities (A)")
    capex = line(cf, "Payment for property, plant and equipment, capital work in progress and intangible assets")
    grants_cash = line(cf, "Receipt of government grant")

    # ---------- Revenue and related parties ----------
    rp_sales = N("n_rp_brainbees_sales") + N("n_rp_ka_sales") + N("n_rp_fc_trading") + N("n_rp_fc_retail") + N("n_rp_kairos_sales")
    nonrp = rev - rp_sales

    # ---------- Valuation at the top of the band ----------
    def valuation(price):
        new_shares = int(IPO["fresh_issue_m"] * 1e6 // price)
        mcap = price * (IPO["pre_issue_shares"] + new_shares) / 1e6
        ev_rep = mcap + rep_nd["FY26"] - IPO["fresh_issue_m"]
        ev_adj = mcap + adj_nd["FY26"] - IPO["fresh_issue_m"]
        return dict(price=price, market_value_m=mcap, ev_reported_m=ev_rep, ev_adjusted_m=ev_adj,
                    ev_ebitda_reported=ev_rep / rep_ebitda["FY26"], ev_ebitda_adjusted=ev_adj / adj_ebitda["FY26"],
                    pe_reported=mcap / pat["FY26"], pe_adjusted=mcap / adj_pat["FY26"])

    # ---------- Red flags (FY26) ----------
    flag_specs = [
        ("Other income as % of profit before tax", (oi / pbt)["FY26"], 0.20, ">", "pct",
         "Profit that doesn't come from selling diapers."),
        ("Grant income as % of profit before tax", (N("n_grant_income") / pbt)["FY26"], 0.15, ">", "pct",
         "Subsidies end; customers' money doesn't."),
        ("Grant income booked with no cash received", N("n_grant_unreceived")["FY26"], 0, ">", "inr_m",
         "Income recognised on an expectation, not a receipt."),
        ("Parent (Brainbees) as % of revenue", (N("n_rp_brainbees_sales") / rev)["FY26"], 0.15, ">", "pct",
         "Pricing may not be arm's length, and volume depends on one owner."),
        ("Top 3 customers as % of revenue", (N("n_top3") / rev)["FY26"], 0.30, ">", "pct", "Losing one customer hurts a lot."),
        ("Operating cash flow / reported EBITDA", (cfo / rep_ebitda)["FY26"], 0.60, "<", "pct", "Profit isn't turning into cash."),
        ("Receivables over 6 months past due", (N("n_ar_over6m") / N("n_ar_gross"))["FY26"], 0.10, ">", "pct",
         "Some may never be collected."),
        ("Rise in receivable days since FY24", dso["FY26"] - dso["FY24"], 15, ">", "days",
         "Customers taking longer to pay, or sales pushed in."),
        ("Adjusted net debt / adjusted EBITDA", (adj_nd / adj_ebitda)["FY26"], 3, ">", "x", "Leverage on repeatable profit."),
        ("Unfulfilled export obligation / annual exports", (N("n_export_oblig") / N("n_export"))["FY26"], 10, ">", "x",
         "Duty saved may have to be paid back with interest."),
        ("Pay growth for a director's relative", N("n_rp_udit")["FY26"] / N("n_rp_udit")["FY25"] - 1, 1.0, ">", "pct", "Pay that may not be at market rates."),
        ("Growth in revenue from unrelated customers", nonrp["FY26"] / nonrp["FY25"] - 1, 0.10, "<", "pct",
         "Shows the business can grow without help from the family."),
        ("Rise in inventory days since FY24", dio["FY26"] - dio["FY24"], 15, ">", "days",
         "Stock piling up can mean slowing sales."),
        ("Fall in gross margin since FY24", ((rev - cogs) / rev)["FY24"] - ((rev - cogs) / rev)["FY26"], 0.03, ">", "pp",
         "Rising input costs or price pressure."),
    ]
    flags = []
    for label, value, thr, op, fmt, why in flag_specs:
        red = value > thr if op == ">" else value < thr
        flags.append(dict(label=label, value=round(value, 4), threshold=thr, op=op, fmt=fmt, status="red" if red else "ok", why=why))

    def statement_rows(df):
        return [dict(item=r.line_item, note=("" if pd.isna(r.note) else str(r.note)), page=int(r.pdf_page),
                     **{y: float(getattr(r, y)) for y in YEARS}) for r in df.itertuples()]

    data = dict(
        meta=dict(company="Swara Baby Products Limited", parent="Brainbees Solutions (FirstCry)",
                  source=DRHP_URL, units="Rs million", years=YEARS,
                  fy_note="FY26 = 1 April 2025 to 31 March 2026", ipo=IPO),
        summary=dict(revenue=rev.rounded(), cogs=cogs.rounded(), gross_margin=(rev - cogs).rounded(),
                     employee=emp.rounded(), other_expenses=oth.rounded(), operating_ebitda=op_ebitda.rounded(),
                     other_income=oi.rounded(), reported_ebitda=rep_ebitda.rounded(), depreciation=dep.rounded(),
                     finance_costs=fin.rounded(), pbt=pbt.rounded(), pat=pat.rounded(),
                     grant_income=N("n_grant_income").rounded()),
        adjustments=[dict(a, values=a["values"].rounded()) for a in adjustments],
        net_debt=dict(borrowings=borrowings.rounded(), cash=cash.rounded(), reported=rep_nd.rounded(),
                      brainbees_loans=(N("n_bb_loan_nc") + N("n_bb_loan_c")).rounded(),
                      items=[dict(d, values=d["values"].rounded()) for d in debt_like]),
        working_capital=dict(receivables=ar.rounded(), inventories=inv.rounded(), payables=ap.rounded(),
                             advances=adv.rounded(), nwc=nwc.rounded(), dso=dso.rounded(1), dio=dio.rounded(1),
                             dpo=dpo.rounded(1)),
        cash=dict(cfo=cfo.rounded(), capex=capex.rounded(), grants_received=grants_cash.rounded(),
                  fcf=(cfo + capex).rounded()),
        revenue=dict(brainbees=N("n_rp_brainbees_sales").rounded(), other_related=(rp_sales - N("n_rp_brainbees_sales")).rounded(),
                     unrelated=nonrp.rounded(), top3=N("n_top3").rounded(), exports=N("n_export").rounded(),
                     discounts=N("n_discounts").rounded(), gross=N("n_gross_rev").rounded()),
        related_parties=dict(udit_pay=N("n_rp_udit").rounded(), alok_pay=N("n_rp_alok").rounded(),
                             bb_interest=N("n_rp_bb_interest").rounded(), bb_rent=N("n_rp_bb_rent").rounded(),
                             kairos_purchases=N("n_rp_kairos_purch").rounded(), ka_sales=N("n_rp_ka_sales").rounded()),
        contingencies=dict(export_obligation=N("n_export_oblig").rounded(), capital_commitments=N("n_cap_commit").rounded(),
                           deferred_grants=(N("n_def_grant_nc") + N("n_def_grant_c")).rounded()),
        defaults=dict(adjusted_ebitda=adj_ebitda.rounded(), adjusted_pat=adj_pat.rounded(), adjusted_net_debt=adj_nd.rounded(),
                      valuation_high=valuation(IPO["price_high"]), valuation_low=valuation(IPO["price_low"])),
        flags=flags,
        statements=dict(profit_and_loss=statement_rows(pl), balance_sheet=statement_rows(bs), cash_flow=statement_rows(cf)),
    )
    return data


def main():
    data = build()
    SITE_DATA.parent.mkdir(parents=True, exist_ok=True)
    SITE_DATA.write_text(json.dumps(data, indent=1))
    d = data["defaults"]
    print(f"Reported EBITDA FY26: {data['summary']['reported_ebitda']['FY26']:,.1f}")
    print(f"Adjusted EBITDA FY26: {d['adjusted_ebitda']['FY26']:,.1f}")
    print(f"Red flags: {sum(f['status'] == 'red' for f in data['flags'])} of {len(data['flags'])}")
    print(f"Wrote {SITE_DATA.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
