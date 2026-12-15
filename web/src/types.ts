export type Year = "FY24" | "FY25" | "FY26";
export const YEARS: Year[] = ["FY24", "FY25", "FY26"];
export type ByYear = Record<Year, number>;

export interface Adjustment {
  key: string;
  label: string;
  type: string;
  on: boolean;
  page: number;
  values: ByYear;
  why: string;
  kid: string;
}

export interface DebtItem {
  key: string;
  label: string;
  on: boolean;
  values: ByYear;
  why: string;
}

export interface Flag {
  label: string;
  value: number;
  threshold: number;
  op: ">" | "<";
  fmt: "pct" | "x" | "days" | "inr_m" | "pp";
  status: "red" | "ok";
  why: string;
}

export interface StatementRow {
  item: string;
  note: string;
  page: number;
  FY24: number;
  FY25: number;
  FY26: number;
}

export interface Data {
  meta: {
    company: string;
    parent: string;
    source: string;
    source_name: string;
    units: string;
    years: Year[];
    fy_note: string;
    ipo: {
      price_low: number;
      price_high: number;
      pre_issue_shares: number;
      fresh_issue_m: number;
      ofs_m: number;
      tax_rate: number;
    };
  };
  summary: Record<
    | "revenue" | "cogs" | "gross_margin" | "employee" | "other_expenses" | "operating_ebitda" | "other_income"
    | "reported_ebitda" | "depreciation" | "finance_costs" | "pbt" | "pat" | "grant_income",
    ByYear
  >;
  adjustments: Adjustment[];
  net_debt: { borrowings: ByYear; cash: ByYear; reported: ByYear; brainbees_loans: ByYear; items: DebtItem[] };
  working_capital: Record<"receivables" | "inventories" | "payables" | "advances" | "nwc" | "dso" | "dio" | "dpo", ByYear>;
  cash: Record<"cfo" | "capex" | "grants_received" | "fcf", ByYear>;
  revenue: Record<"brainbees" | "other_related" | "unrelated" | "top3" | "exports" | "discounts" | "gross", ByYear>;
  related_parties: Record<"udit_pay" | "alok_pay" | "bb_interest" | "bb_rent" | "kairos_purchases" | "ka_sales", ByYear>;
  contingencies: Record<"export_obligation" | "capital_commitments" | "deferred_grants", ByYear>;
  flags: Flag[];
  cases: Record<"seller" | "middle" | "buyer", { label: string; why: string; on: string[]; adjusted_ebitda: ByYear }>;
  peers: {
    source: string;
    price_now: number;
    price_now_date: string;
    rows: { name: string; ev_ebitda: number; pe: number; gross_margin: number; why: string }[];
  };
  stub: {
    label: string;
    revenue: number;
    operating_ebitda: number;
    other_income: number;
    reported_ebitda: number;
    pbt: number;
    pat: number;
    grant_income: number;
    cfo: number;
    operating_margin: number;
    reported_margin: number;
    oi_share_pbt: number;
    grant_share_pbt: number;
    epcg_obligation: number;
    mpidc_cash_received: number;
  };
  statements: Record<"profit_and_loss" | "balance_sheet" | "cash_flow", StatementRow[]>;
}
