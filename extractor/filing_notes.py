"""
Numbers from the notes to Swara's restated financial statements.

Source: the final Red Herring Prospectus (RHP) dated 26 November 2026. The
project started on the July 2026 draft (DRHP); every figure was re-checked
against the RHP and page numbers now point to the RHP. Changes are listed in
output/drhp_vs_rhp_comparison.txt and in the comments below.

Statements (P&L, balance sheet, cash flow) are parsed automatically by
extract_statements.py. Note tables vary too much in layout, so these lines are
captured by hand. Each entry carries its note number and the PDF page, so any
number can be checked against the filing in seconds, and
extractor/verify_notes.py checks every one automatically.

Format: (key, label, note, pdf_page, (FY24, FY25, FY26), comment)
A tuple of (heading, None) starts a new section. Amounts in Rs million.
"""

RHP_URL = "https://www.kotakneo.com/uploads/swara_baby_products_limited_ipo_rhp_0330bfeef1.pdf"
DRHP_URL = "https://nsearchives.nseindia.com/corporate/Registration_02072026083806_DRHP.pdf"
SOURCE_URL = RHP_URL

NOTES = [
    ("Revenue (Note 30, Note 43)", None),
    ("n_sale_products", "Sale of products", 30, 397, (7410.77, 9333.77, 11532.97), ""),
    ("n_other_services", "Sale of services", 30, 397, (25.29, 36.15, 32.88), ""),
    ("n_other_op_rev", "Other operating revenue", 30, 397, (63.54, 59.84, 73.15), ""),
    ("n_diapers", "  of which diapers", 30, 397, (7273.38, 9199.20, 11285.22), ""),
    ("n_wipes", "  of which wipes and napkins", 30, 397, (87.01, 29.70, 94.74), ""),
    ("n_other_prod", "  of which other products", 30, 397, (50.38, 104.87, 153.01), ""),
    ("n_gross_rev", "Revenue at contracted price (before discounts)", 30, 397, (7674.68, 9875.47, 12130.12), ""),
    ("n_returns", "Sales returns", 30, 397, (0.06, 0, 2.46), ""),
    ("n_discounts", "Discounts", 30, 397, (175.02, 445.71, 488.66), ""),
    ("n_india", "Revenue within India", 30, 397, (7482.98, 9319.65, 11464.38), ""),
    ("n_export", "Revenue outside India", 30, 397, (16.62, 110.11, 174.62), ""),
    ("n_top3", "Revenue from 3 customers each above 10% of revenue", 43, 408, (3647.78, 4708.98, 5933.71),
     "DRHP said Rs 4,598.71m for FY26; the RHP restates it to Rs 5,933.71m"),
    ("Other income (Note 31)", None),
    ("n_int_fd", "Interest on fixed deposits", 31, 398, (2.05, 0.45, 1.19), ""),
    ("n_int_secdep", "Interest on security deposits", 31, 398, (0.59, 1.06, 2.28), ""),
    ("n_int_taxref", "Interest on income tax refund", 31, 398, (0.00, 0, 1.27), ""),
    ("n_int_rploan", "Interest on loans to related parties", 31, 398, (0.31, 0, 0), ""),
    ("n_int_subsidy", "Interest on subsidy", 31, 398, (22.07, 0, 26.98),
     "Note 55 (p392): the FY26 amount relates to the previous period"),
    ("n_insurance", "Insurance claim", 31, 398, (0, 2.37, 0), ""),
    ("n_fx_gain", "Gain on foreign currency (net)", 31, 398, (20.59, 9.26, 0), ""),
    ("n_grant_income", "Income from government grants", 31, 398, (113.75, 150.26, 381.40), ""),
    ("n_written_back", "Liabilities written back", 31, 398, (0.31, 0, 0.43), ""),
    ("n_rent_income", "Rental income", 31, 398, (0, 0, 54.43), "Note 42: rent income from Brainbees Rs 54.98m in FY26"),
    ("n_misc_income", "Miscellaneous income", 31, 398, (6.79, 3.49, 17.44), ""),
    ("n_oi_total", "Total other income", 31, 398, (166.46, 166.89, 485.42), ""),
    ("Other expenses and purchases (Notes 32, 38)", None),
    ("n_purchases", "Raw material purchases", 32, 398, (5668.60, 6615.69, 7984.99), ""),
    ("n_adv", "Advertisement and business promotion", 38, 400, (260.73, 671.28, 544.03), ""),
    ("n_fx_loss", "Loss on foreign currency (net)", 38, 400, (0, 0, 7.01), ""),
    ("n_csr", "Corporate social responsibility", 38, 400, (6.78, 13.49, 17.26), ""),
    ("Government grants (Note 55, FY26 items)", None),
    ("n_grant_unreceived", "MPIDC grant recognised with no cash received (Swara Hygiene)", 55, 424, (0, 0, 139.81),
     "No cash by 31 Mar 2026 (DRHP); the RHP adds that Rs 84.50m arrived by 30 Jun 2026"),
    ("n_grant_pli", "PLI grant amortised to profit (Swara Hygiene)", 55, 443, (0, 0, 63.96),
     "Rs 319.78m received, amortised over 10 years"),
    ("n_subsidy_netted", "Interest subsidy netted off finance cost", 55, 424, (0, 0, 19.05), ""),
    ("n_epcg_duty_ka", "Customs duty saved under EPCG (K.A. Enterprises only)", 55, 425, (None, None, 239.68),
     "One subsidiary's figure; the group total is below"),
    ("n_epcg_duty", "EPCG duty payable if exports fall short (whole group)", "Risk factor", 57, (None, None, 734.49),
     "RHP risk-factor table, as at 30 Jun 2026 (closest disclosure to the FY26 year end)"),
    ("n_epcg_interest", "EPCG interest payable on top, if exports fall short", "Risk factor", 57, (None, None, 262.73),
     "Same table: duty + interest = Rs 997.22m in total"),
    ("Related parties (Note 42)", None),
    ("n_rp_brainbees_sales", "Sales to Brainbees Solutions (parent)", 42, 406, (2115.85, 2233.36, 2634.61), ""),
    ("n_rp_ka_sales", "Sales to M/s K.A. Enterprises (director's firm)", 42, 406, (85.42, 85.70, 314.15), ""),
    ("n_rp_fc_trading", "Sales to Firstcry Trading Company", 42, 406, (0, 9.40, 43.06), ""),
    ("n_rp_fc_retail", "Sales to Firstcry Retail DWC LLC", 42, 406, (9.78, 51.59, 2.88), ""),
    ("n_rp_kairos_sales", "Sales to Kairos Hygiene (director's company)", 42, 406, (0, 0.07, 0.17), ""),
    ("n_rp_kairos_purch", "Purchases from Kairos Hygiene", 42, 406, (0, 232.12, 310.97), ""),
    ("n_rp_ka_purch", "Purchases from M/s K.A. Enterprises", 42, 406, (16.39, 1.54, 47.61), ""),
    ("n_rp_bb_interest", "Interest paid to Brainbees on loans", 42, 406, (57.29, 76.00, 76.00), ""),
    ("n_rp_bb_rent", "Rent received from Brainbees", 42, 406, (0, 0, 54.98), ""),
    ("n_rp_alok", "Remuneration: Alok Birla (MD)", 42, 406, (28.80, 31.50, 36.23), ""),
    ("n_rp_udit", "Remuneration: Udit Alok Birla (relative of director)", 42, 406, (9.88, 11.00, 48.48), ""),
    ("n_rp_bb_advance", "Advance from Brainbees (year-end balance)", 42, 406, (0, 0, 119.43), ""),
    ("Borrowings (Notes 21, 25)", None),
    ("n_term_loans_gross", "Term loans from banks (gross, before current maturities)", 21, 387, (1243.76, 1600.00, 2465.44), ""),
    ("n_term_loans", "Term loans from banks (non-current)", 21, 387, (907.32, 1112.77, 1790.10),
     "Derived: gross term loans less current maturities (the RHP shows the gross figure)"),
    ("n_vehicle_nc", "Vehicle loan (non-current)", 21, 387, (0.46, 0.19, 0), ""),
    ("n_bb_loan_nc", "Loan from Brainbees (non-current)", 21, 388, (487.41, 500.00, 500.00),
     "8% interest. DRHP showed FY24 as 522.09; the RHP moves 34.68 of accrued interest to current"),
    ("n_cc", "Cash credit", 25, 388, (264.53, 930.91, 920.83), ""),
    ("n_od", "Bank overdraft", 25, 388, (0, 0, 44.85), ""),
    ("n_wcdl", "Working capital demand loan", 25, 388, (100.00, 0, 0), ""),
    ("n_vehicle_c", "Vehicle loan (current)", 25, 390, (0.38, 0.34, 0), ""),
    ("n_cmltd", "Current maturities of long-term loans", 25, 388, (336.44, 487.23, 675.34), ""),
    ("n_int_accr_bank", "Interest accrued on bank loans", 25, 388, (6.94, 7.58, 13.49), ""),
    ("n_bb_loan_c", "Loan from Brainbees (repayable on demand)", 25, 388, (462.60, 450.00, 450.00), ""),
    ("n_int_accr_rp", "Interest accrued on related-party loans", 25, 388, (34.68, 59.22, 36.00), "FY24 was nil in the DRHP (see the line above)"),
    ("n_company_net_debt", "Net debt as reported by the company", 44, 408, (2599.99, 3447.83, 4387.89), ""),
    ("Other balance sheet detail (Notes 8, 10, 12, 22, 24, 27, 28)", None),
    ("n_grant_receivable", "Government grants receivable (non-current)", 8, 381, (262.84, 244.20, 547.44), ""),
    ("n_capital_adv", "Capital advances", 10, 381, (47.14, 35.05, 599.00), ""),
    ("n_ar_gross", "Trade receivables, gross", 12, 412, (558.31, 1052.72, 1374.75), ""),
    ("n_ar_over6m", "Trade receivables more than 6 months past due", 12, 412, (19.73, 298.71, 158.75),
     "'More than 6 months' row of the credit-risk table (FY25 was mistyped as 298.70 before the checker caught it)"),
    ("n_cap_cred_nc", "Capital creditors (non-current)", 22, 387, (0, 36.73, 0), ""),
    ("n_cap_cred_c", "Capital creditors (current)", 27, 396, (219.47, 162.37, 152.75), ""),
    ("n_def_grant_nc", "Deferred government grant (non-current)", 24, 388, (541.15, 566.28, 1130.65), ""),
    ("n_def_grant_c", "Deferred government grant (current)", 28, 396, (80.06, 91.57, 220.67), ""),
    ("n_rev_advance", "Revenue received in advance", 28, 396, (17.42, 202.27, 234.77), ""),
    ("Commitments and contingencies (Note 48)", None),
    ("n_export_oblig", "Unfulfilled EPCG export obligation", 48, 414, (2752.35, 3695.66, 4472.66),
     "The DRHP text said Rs 4,135.14m for FY26; the RHP corrects it to Rs 4,472.66m"),
    ("n_cap_commit", "Capital commitments not provided for", 48, 414, (336.59, 45.64, 1079.66), ""),
    ("n_corp_guarantee", "Corporate guarantee for a subsidiary's bank lines", 25, 388, (None, None, 1700.00),
     "The RHP says the loans it covers are already group borrowings, so it is not a separate contingent liability"),
    ("n_tax_demand", "Customs demand (set aside on 2 April 2026)", 48, 414, (10.62, 10.62, 10.62), ""),
    ("Acquisition of K.A. Enterprises (Hygiene) on 25 Dec 2025 (Note 53)", None),
    ("n_ka_consideration", "Purchase consideration (paid in shares)", 53, 420, (None, None, 577.44), ""),
    ("n_ka_goodwill", "Goodwill recognised", 53, 420, (None, None, 275.77), ""),
    ("n_ka_pf_rev", "Extra revenue if owned all year", 53, 420, (None, None, 616.94), ""),
    ("n_ka_pf_pbt", "Extra profit before tax if owned all year", 53, 420, (None, None, 26.36), ""),
    ("Company KPIs (MD&A)", None),
    ("n_company_ebitda", "EBITDA as reported by the company", "MD&A", 480, (1535.89, 1627.19, 1927.70),
     "Company EBITDA = PAT + tax + finance cost + D&A, so it includes other income"),
]




# Lines that the filing does not print directly, and how they are built from
# printed lines. verify_notes.py checks these sums instead of searching the PDF.
DERIVED = {
    "n_term_loans": ("n_term_loans_gross", "n_cmltd"),  # first minus second
}

# Three months to 30 June 2026 (the RHP's stub period), used on the Q1_FY27 tab.
Q1_FY27 = {
    "q1_grant_income": ("Income from government grants", 55, 443, 96.98),
    "q1_mpidc_received": ("MPIDC grant cash received by 30 Jun 2026", 55, 424, 84.50),
    "q1_epcg_oblig": ("Unfulfilled EPCG export obligation", 48, 414, 4435.12),
    "q1_top_customers": ("Revenue from 2 customers each above 10% of revenue", 43, 408, 1269.41),
}


def as_dict():
    """key -> {label, note, page, values: {FY24, FY25, FY26}, comment}"""
    out = {}
    for item in NOTES:
        if item[1] is None:
            continue
        key, label, note, page, vals, comment = item
        out[key] = {"label": label, "note": note, "page": page,
                    "values": dict(zip(["FY24", "FY25", "FY26"], vals)), "comment": comment}
    return out
