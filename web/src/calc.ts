import type { Data, Year } from "./types";

export type Switches = Record<string, boolean>;

export function initialSwitches(items: { key: string; on: boolean }[]): Switches {
  return Object.fromEntries(items.map((i) => [i.key, i.on]));
}

/** Reported EBITDA plus every adjustment that is switched on. */
export function adjustedEbitda(d: Data, sw: Switches, y: Year): number {
  return d.adjustments.reduce((sum, a) => sum + (sw[a.key] ? a.values[y] : 0), d.summary.reported_ebitda[y]);
}

export function totalAdjustments(d: Data, sw: Switches, y: Year): number {
  return adjustedEbitda(d, sw, y) - d.summary.reported_ebitda[y];
}

/** Adjustments are pre-tax, so they move profit after tax by (1 - tax rate). */
export function adjustedPat(d: Data, sw: Switches, y: Year): number {
  return d.summary.pat[y] + totalAdjustments(d, sw, y) * (1 - d.meta.ipo.tax_rate);
}

export function adjustedNetDebt(d: Data, sw: Switches, y: Year): number {
  return d.net_debt.items.reduce((sum, i) => sum + (sw[i.key] ? i.values[y] : 0), d.net_debt.reported[y]);
}

export interface Valuation {
  marketValue: number;
  evReported: number;
  evAdjusted: number;
  evEbitdaReported: number;
  evEbitdaAdjusted: number;
  peReported: number;
  peAdjusted: number;
}

/** FY26 multiples at an IPO price. The fresh issue adds shares and cash; the OFS changes neither. */
export function valuation(d: Data, adj: Switches, debt: Switches, price: number): Valuation {
  const ipo = d.meta.ipo;
  const newShares = Math.floor((ipo.fresh_issue_m * 1e6) / price);
  const marketValue = (price * (ipo.pre_issue_shares + newShares)) / 1e6;
  const evReported = marketValue + d.net_debt.reported.FY26 - ipo.fresh_issue_m;
  const evAdjusted = marketValue + adjustedNetDebt(d, debt, "FY26") - ipo.fresh_issue_m;
  return {
    marketValue,
    evReported,
    evAdjusted,
    evEbitdaReported: evReported / d.summary.reported_ebitda.FY26,
    evEbitdaAdjusted: evAdjusted / adjustedEbitda(d, adj, "FY26"),
    peReported: marketValue / d.summary.pat.FY26,
    peAdjusted: marketValue / adjustedPat(d, adj, "FY26"),
  };
}
