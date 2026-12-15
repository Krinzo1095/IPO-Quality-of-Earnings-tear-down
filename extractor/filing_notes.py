"""
Numbers from the notes to Swara's restated financial statements (DRHP, July 2026).

Statements (P&L, balance sheet, cash flow) are parsed automatically by
extract_statements.py. Note tables vary too much in layout, so these lines are
captured by hand. Each entry carries its note number and the PDF page, so any
number can be checked against the filing in seconds.

Format: (key, label, note, pdf_page, (FY24, FY25, FY26), comment)
A tuple of (heading, None) starts a new section. Amounts in Rs million.
"""

DRHP_URL = "https://nsearchives.nseindia.com/corporate/Registration_02072026083806_DRHP.pdf"

NOTES = [
    ("Revenue (Note 30, Note 43)", None),
    ("n_sale_products", "Sale of products", 30, 364, (7410.77, 9333.77, 11532.97), ""),
    ("n_other_services", "Sale of services", 30, 364, (25.29, 36.15, 32.88), ""),
    ("n_other_op_rev", "Other operating revenue", 30, 364, (63.54, 59.84, 73.15), ""),
    ("n_diapers", "  of which diapers", 30, 364, (7273.38, 9199.20, 11285.22), ""),
    ("n_wipes", "  of which wipes and napkins", 30, 364, (87.01, 29.70, 94.74), ""),
    ("n_other_prod", "  of which other products", 30, 364, (50.38, 104.87, 153.01), ""),
    ("n_gross_rev", "Revenue at contracted price (before discounts)", 30, 364, (7674.68, 9875.47, 12130.12), ""),
    ("n_returns", "Sales returns", 30, 364, (0.06, 0, 2.46), ""),
    ("n_discounts", "Discounts", 30, 364, (175.02, 445.71, 488.66), ""),
    ("n_india", "Revenue within India", 30, 364, (7482.98, 9319.65, 11464.38), ""),
    ("n_export", "Revenue outside India", 30, 364, (16.62, 110.11, 174.62), ""),
    ("n_top3", "Revenue from 3 customers each above 10% of revenue", 43, 374, (3647.78, 4708.98, 4598.71), ""),
    ("Other income (Note 31)", None),
    ("n_int_fd", "Interest on fixed deposits", 31, 365, (2.05, 0.45, 1.19), ""),
    ("n_int_secdep", "Interest on security deposits", 31, 365, (0.59, 1.06, 2.28), ""),
    ("n_int_taxref", "Interest on income tax refund", 31, 365, (0.00, 0, 1.27), ""),
    ("n_int_rploan", "Interest on loans to related parties", 31, 365, (0.31, 0, 0), ""),
    ("n_int_subsidy", "Interest on subsidy", 31, 365, (22.07, 0, 26.98),
     "Note 55 (p392): the FY26 amount relates to the previous period"),
    ("n_insurance", "Insurance claim", 31, 365, (0, 2.37, 0), ""),
    ("n_fx_gain", "Gain on foreign currency (net)", 31, 365, (20.59, 9.26, 0), ""),
    ("n_grant_income", "Income from government grants", 31, 365, (113.75, 150.26, 381.40), ""),
    ("n_written_back", "Liabilities written back", 31, 365, (0.31, 0, 0.43), ""),
    ("n_rent_income", "Rental income", 31, 365, (0, 0, 54.43), "Note 42: rent income from Brainbees Rs 54.98m in FY26"),
    ("n_misc_income", "Miscellaneous income", 31, 365, (6.79, 3.49, 17.44), ""),
    ("n_oi_total", "Total other income", 31, 365, (166.46, 166.89, 485.42), ""),
    ("Other expenses and purchases (Notes 32, 38)", None),
    ("n_purchases", "Raw material purchases", 32, 365, (5668.60, 6615.69, 7984.99), ""),
    ("n_adv", "Advertisement and business promotion", 38, 367, (260.73, 671.28, 544.03), ""),
    ("n_fx_loss", "Loss on foreign currency (net)", 38, 367, (0, 0, 7.01), ""),
    ("n_csr", "Corporate social responsibility", 38, 367, (6.78, 13.49, 17.26), ""),
    ("Government grants (Note 55, FY26 items)", None),
    ("n_grant_unreceived", "MPIDC grant recognised with no cash received (Swara Hygiene)", 55, 392, (0, 0, 139.81),
     "Sanction Rs 591.5m; 'Till 31 March 2026 no amount has been received'"),
    ("n_grant_pli", "PLI grant amortised to profit (Swara Hygiene)", 55, 392, (0, 0, 63.96),
     "Rs 319.78m received, amortised over 10 years"),
    ("n_subsidy_netted", "Interest subsidy netted off finance cost", 55, 392, (0, 0, 19.05), ""),
    ("n_epcg_duty", "Customs duty saved under EPCG", 55, 392, (None, None, 239.68),
     "Payable with interest if the export obligation is not met"),
    ("Related parties (Note 42)", None),
    ("n_rp_brainbees_sales", "Sales to Brainbees Solutions (parent)", 42, 372, (2115.85, 2233.36, 2634.61), ""),
    ("n_rp_ka_sales", "Sales to M/s K.A. Enterprises (director's firm)", 42, 372, (85.42, 85.70, 314.15), ""),
    ("n_rp_fc_trading", "Sales to Firstcry Trading Company", 42, 372, (0, 9.40, 43.06), ""),
    ("n_rp_fc_retail", "Sales to Firstcry Retail DWC LLC", 42, 372, (9.78, 51.59, 2.88), ""),
    ("n_rp_kairos_sales", "Sales to Kairos Hygiene (director's company)", 42, 372, (0, 0.07, 0.17), ""),
    ("n_rp_kairos_purch", "Purchases from Kairos Hygiene", 42, 372, (0, 232.12, 310.97), ""),
    ("n_rp_ka_purch", "Purchases from M/s K.A. Enterprises", 42, 372, (16.39, 1.54, 47.61), ""),
    ("n_rp_bb_interest", "Interest paid to Brainbees on loans", 42, 372, (57.29, 76.00, 76.00), ""),
    ("n_rp_bb_rent", "Rent received from Brainbees", 42, 373, (0, 0, 54.98), ""),
    ("n_rp_alok", "Remuneration: Alok Birla (MD)", 42, 372, (28.80, 31.50, 36.23), ""),
    ("n_rp_udit", "Remuneration: Udit Alok Birla (relative of director)", 42, 372, (9.88, 11.00, 48.48), ""),
    ("n_rp_bb_advance", "Advance from Brainbees (year-end balance)", 42, 373, (0, 0, 119.43), ""),
    ("Borrowings (Notes 21, 25)", None),
    ("n_term_loans", "Term loans from banks (non-current)", 21, 356, (907.32, 1112.77, 1790.10), ""),
    ("n_vehicle_nc", "Vehicle loan (non-current)", 21, 356, (0.46, 0.19, 0), ""),
    ("n_bb_loan_nc", "Loan from Brainbees (non-current)", 21, 356, (522.09, 500.00, 500.00), "8% interest"),
    ("n_cc", "Cash credit", 25, 357, (264.53, 930.91, 920.83), ""),
    ("n_od", "Bank overdraft", 25, 357, (0, 0, 44.85), ""),
    ("n_wcdl", "Working capital demand loan", 25, 357, (100.00, 0, 0), ""),
    ("n_vehicle_c", "Vehicle loan (current)", 25, 357, (0.38, 0.34, 0), ""),
    ("n_cmltd", "Current maturities of long-term loans", 25, 357, (336.44, 487.23, 675.34), ""),
    ("n_int_accr_bank", "Interest accrued on bank loans", 25, 357, (6.94, 7.58, 13.49), ""),
    ("n_bb_loan_c", "Loan from Brainbees (repayable on demand)", 25, 357, (462.60, 450.00, 450.00), ""),
    ("n_int_accr_rp", "Interest accrued on related-party loans", 25, 357, (0, 59.22, 36.00), ""),
    ("n_company_net_debt", "Net debt as reported by the company", 44, 374, (2599.99, 3447.83, 4387.89), ""),
    ("Other balance sheet detail (Notes 8, 10, 12, 22, 24, 27, 28)", None),
    ("n_grant_receivable", "Government grants receivable (non-current)", 8, 351, (262.84, 244.20, 547.44), ""),
    ("n_capital_adv", "Capital advances", 10, 351, (47.14, 35.05, 599.00), ""),
    ("n_ar_gross", "Trade receivables, gross", 12, 351, (558.31, 1052.72, 1374.75), ""),
    ("n_ar_over6m", "Trade receivables more than 6 months past due", 12, 351, (19.73, 298.70, 158.75),
     "Sum of the 6m-1y, 1-2y, 2-3y and 3y+ buckets"),
    ("n_cap_cred_nc", "Capital creditors (non-current)", 22, 356, (0, 36.73, 0), ""),
    ("n_cap_cred_c", "Capital creditors (current)", 27, 363, (219.47, 162.37, 152.75), ""),
    ("n_def_grant_nc", "Deferred government grant (non-current)", 24, 357, (541.15, 566.28, 1130.65), ""),
    ("n_def_grant_c", "Deferred government grant (current)", 28, 363, (80.06, 91.57, 220.67), ""),
    ("n_rev_advance", "Revenue received in advance", 28, 363, (17.42, 202.27, 234.77), ""),
    ("Commitments and contingencies (Note 48)", None),
    ("n_export_oblig", "Unfulfilled EPCG export obligation", 48, 380, (2752.35, 3695.66, 4472.66),
     "Text on the same page says Rs 4,135.14m for FY26: ask management"),
    ("n_cap_commit", "Capital commitments not provided for", 48, 380, (336.59, 45.64, 1079.66), ""),
    ("n_corp_guarantee", "Corporate guarantee for a subsidiary's bank lines", 48, 380, (0, 1400.00, 1700.00), ""),
    ("n_tax_demand", "Customs demand (set aside on 2 April 2026)", 48, 380, (10.62, 10.62, 10.62), ""),
    ("Acquisition of K.A. Enterprises (Hygiene) on 25 Dec 2025 (Note 53)", None),
    ("n_ka_consideration", "Purchase consideration (paid in shares)", 53, 388, (None, None, 577.56), ""),
    ("n_ka_goodwill", "Goodwill recognised", 53, 388, (None, None, 275.77), ""),
    ("n_ka_pf_rev", "Extra revenue if owned all year", 53, 388, (None, None, 616.94), ""),
    ("n_ka_pf_pbt", "Extra profit before tax if owned all year", 53, 388, (None, None, 26.36), ""),
    ("Company KPIs (MD&A)", None),
    ("n_company_ebitda", "EBITDA as reported by the company", "MD&A", 440, (1535.89, 1627.19, 1927.70),
     "Company EBITDA = PAT + tax + finance cost + D&A, so it includes other income"),
]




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
