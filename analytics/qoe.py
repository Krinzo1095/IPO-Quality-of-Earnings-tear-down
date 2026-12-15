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
from filing_notes import Q1_FY27, SOURCE_URL, as_dict  # noqa: E402

sys.path.insert(0, str(ROOT / "databook"))
from build_databook import PEER_SOURCE, PEERS, SWARA_PRICE_NOW  # noqa: E402

OUT = ROOT / "output"
SITE_DATA = ROOT / "web" / "public" / "data" / "swara.json"
YEARS = ["FY24", "FY25", "FY26"]

# IPO inputs. Shares, fresh issue and OFS are from the RHP; the RHP leaves the
# price blank ([●]), so the band and the final price come from the price-band
# announcement and listing reports (issue priced at Rs 111, listed 9 Dec 2026).
IPO = {"price_low": 105, "price_high": 111, "pre_issue_shares": 244_284_747,
       "fresh_issue_m": 5000.0, "ofs_m": 3000.0, "tax_rate": 0.25168,
       "sources": {"pre_issue_shares": "RHP p90", "fresh_issue_m": "RHP cover page", "ofs_m": "RHP cover page",
                   "tax_rate": "RHP p402 (Note 39) and p186: 22% + 10% surcharge + 4% cess under the concessional regime",
                   "price": "Price band announcement (Nov 2026); issue priced at the top, Rs 111"}}

# Three views of which adjustments to make. "buyer" is the base case used for
# the headline: every non-operating item out. The others show how far a
# reasonable person could disagree.
CASES = {
    "seller": {"label": "Light (seller's view)", "on": {"interest", "subsidy_interest", "one_offs"},
               "why": "Only finance income, prior-period items and one-offs come out. Grants and rent stay in."},
    "middle": {"label": "Middle", "on": {"interest", "subsidy_interest", "one_offs", "rent", "grant_unreceived", "grant_other"},
               "why": "Also removes rent from the parent and capital grants, but keeps the PLI incentive as operating, since it is paid per unit produced."},
    "buyer": {"label": "Strict (buyer's view, base case)", "on": {"interest", "subsidy_interest", "one_offs", "rent",
                                                                 "grant_unreceived", "grant_other", "grant_pli"},
              "why": "All other income out: adjusted EBITDA = operating EBITDA. This is the headline case."},
}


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


def q1(df, label, nth=0):
    """The Q1 FY27 (three months to 30 June 2026) value of one line."""
    hit = df[df["line_item"].str.lower() == label.lower()]
    return float(hit.iloc[nth]["Q1FY27"])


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
        dict(key="interest", label="Interest income", type="Non-operating", on=True, page=398,
             values=-(N("n_int_fd") + N("n_int_secdep") + N("n_int_taxref") + N("n_int_rploan")),
             why="Finance income belongs below EBITDA, next to finance costs.",
             kid="Money the bank paid Swara for keeping cash there. Nice, but it isn't from selling diapers."),
        dict(key="subsidy_interest", label="Interest on subsidy (earlier period)", type="Out of period", on=True, page=424,
             values=-N("n_int_subsidy"),
             why="Note 55 says the FY26 amount relates to the previous period.",
             kid="Last year's pocket money that arrived late. It shouldn't count as this year's earnings."),
        dict(key="grant_unreceived", label="Grant booked with no cash received", type="Non-cash, at risk", on=True, page=424,
             values=-N("n_grant_unreceived"),
             why="₹14.0 Cr booked as income in FY26 before any of the ₹59.2 Cr sanction had arrived. The RHP shows ₹8.5 Cr received by June 2026.",
             kid="Writing down a gift as 'received' when it hasn't arrived yet."),
        dict(key="grant_pli", label="PLI incentive amortised", type="Government support", on=True, page=443,
             values=-N("n_grant_pli"),
             why="Time-limited production incentive tied to targets. The middle case keeps it as operating, since it is earned per unit produced.",
             kid="A reward from the government for making lots of diapers. It stops after a few years."),
        dict(key="grant_other", label="Other government grant income", type="Government support", on=True, page=398,
             values=-(N("n_grant_income") - N("n_grant_unreceived") - N("n_grant_pli")),
             why="Mostly state capital subsidies spread over the life of the machines. Not cash from customers.",
             kid="Help from the state to buy machines, counted a little each year. Customers didn't pay it."),
        dict(key="rent", label="Rental income from Brainbees", type="Non-core, related party", on=True, page=406,
             values=-N("n_rent_income"),
             why="Rent from the parent company is not part of making and selling diapers.",
             kid="Swara rented space to its own parent. That's rent, not lemonade sales."),
        dict(key="fx", label="Foreign exchange gains and losses", type="Judgement", on=False, page=400,
             values=-N("n_fx_gain") + N("n_fx_loss"),
             why="Off by default: about 40% of purchases are imported, so currency moves are part of the business.",
             kid="Prices change when you buy from other countries. Since Swara buys a lot abroad, we keep this in."),
        dict(key="one_offs", label="Other one-off income", type="Non-recurring", on=True, page=398,
             values=-(N("n_insurance") + N("n_written_back") + N("n_misc_income")),
             why="Insurance claims, write-backs and miscellaneous items that don't repeat.",
             kid="Coins found under the sofa. Nice, but don't expect them every year."),
        dict(key="esop", label="Add back share-based pay", type="Non-cash", on=False, page=399,
             values=line(pl, "(ii) Share based payment expense"),
             why="Off by default to stay conservative: staff cost is real even if the parent pays it.",
             kid="Workers were paid partly in shares. It's still pay, so we leave it in."),
        dict(key="proforma_ka", label="Pro forma: full year of K.A. Enterprises", type="Pro forma", on=False, page=420,
             values=fy26_only(N("n_ka_pf_pbt")["FY26"]),
             why="Off by default: the filing gives profit before tax, not EBITDA, so this is only a proxy.",
             kid="Swara bought another stand in December. This guesses what a full year together would look like."),
    ]
    total_adj = zero()
    for a in adjustments:
        if a["on"]:
            total_adj = total_adj + a["values"]
    adj_ebitda = rep_ebitda + total_adj
    cases = {}
    for ck, c in CASES.items():
        t = sum((a["values"] for a in adjustments if a["key"] in c["on"]), zero())
        cases[ck] = dict(label=c["label"], why=c["why"], on=sorted(c["on"]), adjusted_ebitda=(rep_ebitda + t).rounded())
    assert cases["buyer"]["adjusted_ebitda"] == adj_ebitda.rounded(), "base case must equal the default switches"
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
             why="₹73.4 Cr of customs duty becomes payable if a ₹447 Cr export obligation isn't met by FY28-FY32. Exports are ₹17.5 Cr a year. RHP risk-factor table, p57."),
        dict(key="epcg_interest", label="EPCG interest if exports fall short", on=False,
             values=fy26_only(N("n_epcg_interest")["FY26"]),
             why="Off by default: a worst case. Another ₹26.3 Cr of interest on top of the duty (RHP p57)."),
        dict(key="grant_receivable", label="Less: grants receivable", on=False, values=-N("n_grant_receivable"),
             why="Only cash-like if the state actually pays."),
    ]
    adj_nd = rep_nd + sum((d["values"] for d in debt_like if d["on"]), zero())

    # ---------- Working capital and cash ----------
    ar, inv = line(bs, "(i) Trade receivables"), line(bs, "Inventories")
    ap = line(bs, "total outstanding dues of micro enterprises and small enterprises") + \
        line(bs, "total outstanding dues of creditors other than micro enterprises and small enterprises")
    adv = N("n_rev_advance")
    nwc = ar + inv - ap - adv
    dso, dio, dpo = ar / rev * 365, inv / cogs * 365, ap / cogs * 365
    cfo = line(cf, "Net cash flows generated from operating activities (A)")
    capex = line(cf, "Payment for property, plant and equipment, capital work in progress and intangible assets "
                     "(including capital advances)")
    grants_cash = line(cf, "Receipt of government grant")

    # ---------- Q1 FY27 stub period (three months to 30 June 2026, RHP only) ----------
    q_rev = q1(pl, "Revenue from operations")
    q_cogs = q1(pl, "Cost of materials consumed") + q1(pl, "Purchase of stock-in-trade") + \
        q1(pl, "Changes in inventories of finished goods, stock-in-trade and work-in-progress")
    q_op = q_rev - q_cogs - q1(pl, "(i) Employee benefit expense") - q1(pl, "(ii) Share based payment expense") - \
        q1(pl, "Other expenses")
    q_oi, q_pbt, q_pat = q1(pl, "Other income"), q1(pl, "Profit before tax"), q1(pl, "Profit for the year")
    q_rep = q_op + q_oi
    assert abs(q_rep - q1(pl, "Depreciation and amortisation expenses") - q1(pl, "Finance costs") - q_pbt) < 0.05
    q_grant = Q1_FY27["q1_grant_income"][3]
    stub = dict(label="Q1 FY27 (three months to 30 June 2026)", revenue=round(q_rev, 2), operating_ebitda=round(q_op, 2),
                other_income=round(q_oi, 2), reported_ebitda=round(q_rep, 2), pbt=round(q_pbt, 2), pat=round(q_pat, 2),
                grant_income=q_grant, cfo=round(q1(cf, "Net cash flows generated from operating activities (A)"), 2),
                operating_margin=round(q_op / q_rev, 4), reported_margin=round(q_rep / q_rev, 4),
                oi_share_pbt=round(q_oi / q_pbt, 4), grant_share_pbt=round(q_grant / q_pbt, 4),
                epcg_obligation=Q1_FY27["q1_epcg_oblig"][3], mpidc_cash_received=Q1_FY27["q1_mpidc_received"][3])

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
                  source=SOURCE_URL, source_name="Red Herring Prospectus, 26 Nov 2026", units="Rs million", years=YEARS,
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
        cases=cases,
        peers=dict(source=PEER_SOURCE, price_now=SWARA_PRICE_NOW, price_now_date="15 Dec 2026",
                   rows=[dict(name=n, ev_ebitda=e, pe=pe, gross_margin=g, why=w) for n, e, pe, g, w in PEERS]),
        stub=stub,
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
