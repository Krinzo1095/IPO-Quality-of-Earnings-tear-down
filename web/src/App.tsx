import { useEffect, useMemo, useState } from "react";
import type { Data, Year } from "./types";
import { YEARS } from "./types";
import { adjustedEbitda, adjustedNetDebt, adjustedPat, initialSwitches, valuation, type Switches } from "./calc";
import { concepts, questions, sections, type Mode } from "./content";
import { cr, crNum, days, fmtFlag, mult, pct, pdfPage } from "./format";
import { GroupedBars, StackedRows, Waterfall, type Step } from "./components/Charts";

const NAV = [
  ["bridge", "Bridge"],
  ["valuation", "Valuation"],
  ["cash", "Cash"],
  ["customers", "Customers"],
  ["debt", "Debt"],
  ["quarter", "Q1 FY27"],
  ["flags", "Red flags"],
  ["statements", "Statements"],
  ["concepts", "Concepts"],
] as const;

export default function App() {
  const [data, setData] = useState<Data | null>(null);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    fetch("./data/swara.json")
      .then((r) => (r.ok ? r.json() : Promise.reject(new Error(`HTTP ${r.status}`))))
      .then(setData)
      .catch((e) => setError(String(e)));
  }, []);

  if (error) return <div className="loading">Couldn't load the data file: {error}</div>;
  if (!data) return <div className="loading">Loading the filing…</div>;
  return <Dashboard d={data} />;
}

function Dashboard({ d }: { d: Data }) {
  const [mode, setMode] = useState<Mode>("pro");
  const [year, setYear] = useState<Year>("FY26");
  const [adj, setAdj] = useState<Switches>(() => initialSwitches(d.adjustments));
  const [debt, setDebt] = useState<Switches>(() => initialSwitches(d.net_debt.items));
  const [price, setPrice] = useState(d.meta.ipo.price_high);

  const rep = d.summary.reported_ebitda;
  const adjE = useMemo(() => Object.fromEntries(YEARS.map((y) => [y, adjustedEbitda(d, adj, y)])) as Record<Year, number>, [d, adj]);
  const share = adjE.FY26 / rep.FY26;
  const redCount = d.flags.filter((f) => f.status === "red").length;
  const val = valuation(d, adj, debt, price);
  const val0 = valuation(d, adj, debt, d.meta.ipo.price_high);
  const isDefault =
    d.adjustments.every((a) => adj[a.key] === a.on) && d.net_debt.items.every((i) => debt[i.key] === i.on);

  const resetAll = () => {
    setAdj(initialSwitches(d.adjustments));
    setDebt(initialSwitches(d.net_debt.items));
  };
  const caseKeys = ["seller", "middle", "buyer"] as const;
  const activeCase =
    caseKeys.find((k) => d.adjustments.every((a) => adj[a.key] === d.cases[k].on.includes(a.key))) ?? "custom";
  const applyCase = (k: string) => {
    if (k === "custom") return;
    const on = d.cases[k as (typeof caseKeys)[number]].on;
    setAdj(Object.fromEntries(d.adjustments.map((a) => [a.key, on.includes(a.key)])));
  };

  return (
    <>
      <header className="topbar">
        <div className="topbar-inner">
          <a href="#top" className="brand">
            <span className="brand-mark">QoE</span> Swara Baby Products
          </a>
          <nav className="nav">
            {NAV.map(([id, label]) => (
              <a key={id} href={`#${id}`}>{label}</a>
            ))}
          </nav>
          <Segmented
            label="Explain it like"
            value={mode}
            onChange={(v) => setMode(v as Mode)}
            options={[["pro", "a pro"], ["kid", "I'm 10"]]}
          />
        </div>
      </header>

      <main id="top">
        <section className="hero">
          <p className="kicker">IPO quality-of-earnings teardown · final prospectus, 26 Nov 2026 · listed 9 Dec 2026</p>
          {mode === "pro" ? (
            <h1>
              Only <em>{pct(share, 0)}</em> of Swara's reported FY26 EBITDA comes from making and selling diapers.
            </h1>
          ) : (
            <h1>
              Swara says it earned {cr(rep.FY26, 0)}. About <em>{cr(adjE.FY26, 0)}</em> came from selling diapers.
            </h1>
          )}
          <p className="lede">
            {mode === "pro"
              ? "A financial due diligence view of the IPO, built only from the public filing: a Python extractor pulls the restated statements, an Excel databook normalises earnings, net debt and working capital, and this page lets you test every judgement call."
              : "Before buying part of a company, careful investors check which profits are real and will happen again. This page does that check on a diaper maker that just listed, using its own 534-page report."}
          </p>
          <div className="stats">
            <Stat label="Reported EBITDA, FY26" value={cr(rep.FY26)} note="Company KPI, includes other income" />
            <Stat label="Adjusted EBITDA, FY26" value={cr(adjE.FY26)} note={`${pct(adjE.FY26 / d.summary.revenue.FY26)} margin vs ${pct(rep.FY26 / d.summary.revenue.FY26)} reported`} accent />
            <Stat label="Operating cash flow, FY26" value={cr(d.cash.cfo.FY26)} note={`${pct(d.cash.cfo.FY26 / rep.FY26, 0)} of reported EBITDA`} />
            <Stat label="Red flags" value={`${redCount} of ${d.flags.length}`} note="Rules that need a closer look" />
          </div>
          {!isDefault && (
            <p className="custom-note">
              You've changed some switches, so these numbers reflect your view. <button className="link" onClick={resetAll}>Reset to the base case</button>
            </p>
          )}
        </section>

        <Section id="bridge" n={1} mode={mode}>
          <div className="year-row">
            <Segmented label="Year" value={year} onChange={(v) => setYear(v as Year)} options={YEARS.map((y) => [y, y])} />
            <Segmented
              label="Case"
              value={activeCase}
              onChange={applyCase}
              options={[["seller", "Light"], ["middle", "Middle"], ["buyer", "Strict (base)"], ...(activeCase === "custom" ? [["custom", "Yours"] as const] : [])]}
            />
          </div>
          <p className="caption case-note">
            {activeCase === "custom"
              ? "Your own mix of switches."
              : `${d.cases[activeCase].label}: ${d.cases[activeCase].why}`}{" "}
            FY26 adjusted EBITDA ranges from {cr(d.cases.buyer.adjusted_ebitda.FY26, 0)} (strict) to {cr(d.cases.seller.adjusted_ebitda.FY26, 0)} (light).
          </p>
          <div className="bridge">
            <div className="card chart-card">
              <Waterfall
                steps={[
                  { label: "Reported EBITDA", value: rep[year], kind: "total" },
                  ...d.adjustments
                    .filter((a) => adj[a.key] && Math.abs(a.values[year]) > 0.005)
                    .map<Step>((a) => ({ label: a.label, value: a.values[year], kind: "step" })),
                  { label: "Adjusted EBITDA", value: adjE[year], kind: "total" },
                ]}
              />
              <p className="caption">
                Adjusted EBITDA is {pct(adjE[year] / rep[year], 0)} of reported in {year}. Margin {pct(adjE[year] / d.summary.revenue[year])} vs{" "}
                {pct(rep[year] / d.summary.revenue[year])}.
              </p>
            </div>
            <ul className="adj-list">
              {d.adjustments.map((a) => (
                <li key={a.key} className={adj[a.key] ? "on" : "off"}>
                  <div className="adj-head">
                    <Toggle checked={adj[a.key]} onChange={(v) => setAdj({ ...adj, [a.key]: v })} label={a.label} />
                    <span className="adj-amt">{Math.abs(a.values[year]) > 0.005 ? crNum(a.values[year]) : "-"}</span>
                  </div>
                  <div className="adj-meta">
                    <span className="tag">{a.type}</span>
                    <a href={pdfPage(d.meta.source, a.page)} target="_blank" rel="noreferrer" title={`Opens the prospectus PDF. If your browser doesn't jump, scroll to page ${a.page}.`}>RHP p.{a.page}</a>
                  </div>
                  <p>{mode === "pro" ? a.why : a.kid}</p>
                </li>
              ))}
            </ul>
          </div>
        </Section>

        <Section id="valuation" n={2} mode={mode}>
          <div className="card slider-card">
            <label htmlFor="price">
              IPO price <strong>₹{price}</strong> per share
            </label>
            <input
              id="price"
              type="range"
              min={90}
              max={d.meta.ipo.price_high}
              step={1}
              value={price}
              onChange={(e) => setPrice(Number(e.target.value))}
            />
            <div className="range-ends">
              <span>₹90</span>
              <span>Market value after IPO {cr(val.marketValue, 0)}</span>
              <span>₹{d.meta.ipo.price_high}</span>
            </div>
          </div>
          <div className="compare">
            <Compare label="EV / EBITDA" a={val.evEbitdaReported} b={val.evEbitdaAdjusted} />
            <Compare label="Price / earnings" a={val.peReported} b={val.peAdjusted} />
          </div>
          <p className="caption">
            {mode === "pro"
              ? `On adjusted numbers you pay ${pct(val.evEbitdaAdjusted / val.evEbitdaReported - 1, 0)} more per rupee of EBITDA than the headline suggests. The IPO band was ₹${d.meta.ipo.price_low}-${d.meta.ipo.price_high}; the shares traded at ₹${d.peers.price_now} on ${d.peers.price_now_date}.`
              : `Same price tag, smaller real earnings. It's like paying ₹${val.evEbitdaAdjusted.toFixed(0)} for every ₹1 the stand really earns each year, instead of ₹${val.evEbitdaReported.toFixed(0)}.`}
            {price !== d.meta.ipo.price_high && ` At ₹${d.meta.ipo.price_high} it would be ${mult(val0.evEbitdaAdjusted)}.`}
          </p>
          <div className="card table-card peers">
            <h3>Loose peers: listed Indian personal-care companies</h3>
            <div className="table-wrap">
              <table>
                <thead>
                  <tr><th>Company</th><th className="num">EV / EBITDA</th><th className="num">P/E</th><th className="num">Gross margin</th></tr>
                </thead>
                <tbody>
                  {d.peers.rows.map((p) => (
                    <tr key={p.name} title={p.why}><td>{p.name}</td><td className="num">{mult(p.ev_ebitda)}</td><td className="num">{mult(p.pe)}</td><td className="num">{pct(p.gross_margin, 0)}</td></tr>
                  ))}
                  <tr className="total">
                    <td>Swara at ₹{price}, adjusted</td><td className="num">{mult(val.evEbitdaAdjusted)}</td><td className="num">{mult(val.peAdjusted)}</td>
                    <td className="num">{pct(d.summary.gross_margin.FY26 / d.summary.revenue.FY26, 0)}</td>
                  </tr>
                </tbody>
              </table>
            </div>
            <p className="caption">
              {mode === "pro"
                ? "The prospectus says no listed company is truly comparable. These brands earn about twice Swara's gross margin, carry little debt and don't sell a quarter of their output to a parent, so a discount to their median is expected. "
                : "These are bigger, richer cousins, not twins. Swara keeps less from each sale, so it should cost less per rupee of profit. "}
              {d.peers.source}.
            </p>
          </div>
        </Section>

        <Section id="cash" n={3} mode={mode}>
          <div className="card chart-card">
            <Legend items={[["Reported EBITDA", "s-rep"], ["Adjusted EBITDA", "s-adj"], ["Operating cash flow", "s-cash"], ["Free cash flow after grants", "s-fcf"]]} />
            <GroupedBars
              categories={YEARS}
              series={[
                { name: "Reported EBITDA", cls: "s-rep", values: YEARS.map((y) => rep[y]) },
                { name: "Adjusted EBITDA", cls: "s-adj", values: YEARS.map((y) => adjE[y]) },
                { name: "Operating cash flow", cls: "s-cash", values: YEARS.map((y) => d.cash.cfo[y]) },
                { name: "Free cash flow after grants", cls: "s-fcf", values: YEARS.map((y) => d.cash.fcf[y] + d.cash.grants_received[y]) },
              ]}
            />
          </div>
          <div className="facts">
            <Fact big={pct(d.cash.cfo.FY26 / rep.FY26, 0)} text="of FY26 reported EBITDA turned into operating cash" />
            <Fact big={cr(-d.cash.capex.FY26, 0)} text="spent on capex in FY26, against operating cash of" small={cr(d.cash.cfo.FY26, 0)} />
            <Fact big={days(d.working_capital.dso.FY26)} text={`receivable days in FY26, up from ${days(d.working_capital.dso.FY24)} in FY24`} />
          </div>
          <p className="caption">
            The final prospectus restated FY26 operating cash flow from ₹18.5 Cr to {cr(d.cash.cfo.FY26)} by moving ₹56.4 Cr of capital advances
            from operating to investing. Total cash didn't change, only where it is shown, but it is exactly the kind of change a diligence team asks about.
          </p>
        </Section>

        <Section id="customers" n={4} mode={mode}>
          <div className="card chart-card">
            <Legend items={[["Brainbees (parent)", "c-bb"], ["Other related parties", "c-rp"], ["Unrelated customers", "c-un"]]} />
            <StackedRows
              rows={YEARS.map((y) => ({ label: y, values: [d.revenue.brainbees[y], d.revenue.other_related[y], d.revenue.unrelated[y]] }))}
              segments={[{ name: "Brainbees", cls: "c-bb" }, { name: "Other related", cls: "c-rp" }, { name: "Unrelated", cls: "c-un" }]}
            />
          </div>
          <div className="facts">
            <Fact big={pct(d.revenue.top3.FY26 / d.summary.revenue.FY26, 0)} text="of FY26 revenue came from just three customers" />
            <Fact big={cr(d.related_parties.ka_sales.FY26)} text={`sold to a director's firm in FY26, up from ${cr(d.related_parties.ka_sales.FY25)}`} />
            <Fact big={pct(d.revenue.exports.FY26 / d.summary.revenue.FY26)} text="of revenue from exports, against a large export obligation (see Debt)" />
          </div>
        </Section>

        <Section id="debt" n={5} mode={mode}>
          <div className="bridge">
            <div className="card chart-card">
              <Waterfall
                steps={[
                  { label: "Borrowings", value: d.net_debt.borrowings.FY26, kind: "total" },
                  { label: "Less cash and bank", value: -d.net_debt.cash.FY26, kind: "step" },
                  ...d.net_debt.items
                    .filter((i) => debt[i.key] && Math.abs(i.values.FY26) > 0.005)
                    .map<Step>((i) => ({ label: i.label, value: i.values.FY26, kind: "step" })),
                  { label: "Adjusted net debt", value: adjustedNetDebt(d, debt, "FY26"), kind: "total" },
                ]}
              />
              <p className="caption">
                31 March 2026. Adjusted net debt is {mult(adjustedNetDebt(d, debt, "FY26") / adjE.FY26)} adjusted EBITDA. Brainbees lends{" "}
                {cr(d.net_debt.brainbees_loans.FY26, 0)} of it at 8%.
              </p>
            </div>
            <ul className="adj-list">
              {d.net_debt.items.map((i) => (
                <li key={i.key} className={debt[i.key] ? "on" : "off"}>
                  <div className="adj-head">
                    <Toggle checked={debt[i.key]} onChange={(v) => setDebt({ ...debt, [i.key]: v })} label={i.label} />
                    <span className="adj-amt">{crNum(i.values.FY26)}</span>
                  </div>
                  <p>{i.why}</p>
                </li>
              ))}
            </ul>
          </div>
        </Section>

        <Section id="quarter" n={6} mode={mode}>
          <div className="facts">
            <Fact big={pct(d.stub.operating_margin)} text={`operating EBITDA margin in April to June 2026, down from ${pct(d.summary.operating_ebitda.FY26 / d.summary.revenue.FY26)} in FY26 and ${pct(d.summary.operating_ebitda.FY24 / d.summary.revenue.FY24)} in FY24`} />
            <Fact big={pct(d.stub.oi_share_pbt, 0)} text={`of the quarter's profit before tax was other income (${pct(d.summary.other_income.FY26 / d.summary.pbt.FY26, 0)} in FY26). Grants alone were ${pct(d.stub.grant_share_pbt, 0)}.`} />
            <Fact big={cr(d.stub.mpidc_cash_received)} text="of the MPIDC grant arrived by June, against ₹14.0 Cr booked as FY26 income with no cash at the time" />
          </div>
          <p className="caption">
            {d.stub.label}: revenue {cr(d.stub.revenue)}, reported EBITDA {cr(d.stub.reported_ebitda)}, operating EBITDA {cr(d.stub.operating_ebitda)}, operating cash flow {cr(d.stub.cfo)}. Source: RHP pages 361 to 363 and the grant table on page 443.
          </p>
        </Section>

        <Section id="flags" n={7} mode={mode}>
          <div className="flags">
            {d.flags.map((f) => (
              <div key={f.label} className={`flag ${f.status}`}>
                <span className="pill">{f.status === "red" ? "Look closer" : "OK"}</span>
                <h3>{f.label}</h3>
                <p className="flag-num">
                  {fmtFlag(f.value, f.fmt)} <span className="muted">flag if {f.op === ">" ? "above" : "below"} {fmtFlag(f.threshold, f.fmt)}</span>
                </p>
                <p className="muted">{f.why}</p>
              </div>
            ))}
          </div>
          <div className="card questions">
            <h3>{mode === "pro" ? "Questions for management" : "What we'd ask the company"}</h3>
            <ol>
              {questions.map((q) => (
                <li key={q}>{q}</li>
              ))}
            </ol>
          </div>
        </Section>

        <Section id="statements" n={8} mode={mode}>
          <Statements d={d} />
        </Section>

        <Section id="concepts" n={9} mode={mode}>
          <div className="concepts">
            {concepts.map((c) => (
              <div key={c.term} className="concept">
                <h3>{c.term}</h3>
                <p>{mode === "pro" ? c.pro : c.kid}</p>
              </div>
            ))}
          </div>
        </Section>
      </main>

      <footer className="footer">
        <div>
          <p>
            Source: <a href={d.meta.source} target="_blank" rel="noreferrer">Swara Baby Products {d.meta.source_name}</a>, restated consolidated
            financial information, FY24 to FY26 and the quarter to June 2026. The project began on the July 2026 draft (DRHP); every number was
            re-checked against the final prospectus. Adjusted P/E applies a {pct(d.meta.ipo.tax_rate)} tax rate to adjustments. FY26 adjusted profit after tax at the
            current switches: {cr(adjustedPat(d, adj, "FY26"))}.
          </p>
          <p className="muted">
            An independent learning project, not investment advice. Numbers come from public filings, and the adjustments are judgement calls you can change above.
          </p>
        </div>
      </footer>
    </>
  );
}

function Section({ id, n, mode, children }: { id: string; n: number; mode: Mode; children: React.ReactNode }) {
  const s = sections[id];
  return (
    <section id={id} className="section">
      <div className="section-head">
        <span className="section-n">{String(n).padStart(2, "0")}</span>
        <h2>{s.title}</h2>
      </div>
      <p className="section-lead">{s.lead[mode]}</p>
      {children}
    </section>
  );
}

function Stat({ label, value, note, accent }: { label: string; value: string; note: string; accent?: boolean }) {
  return (
    <div className={`stat${accent ? " accent" : ""}`}>
      <span className="stat-label">{label}</span>
      <span className="stat-value">{value}</span>
      <span className="stat-note">{note}</span>
    </div>
  );
}

function Compare({ label, a, b }: { label: string; a: number; b: number }) {
  return (
    <div className="card compare-card">
      <span className="stat-label">{label}, FY26</span>
      <div className="compare-row">
        <div>
          <span className="compare-num">{mult(a)}</span>
          <span className="muted">on reported</span>
        </div>
        <span className="arrow" aria-hidden>→</span>
        <div>
          <span className="compare-num accent-text">{mult(b)}</span>
          <span className="muted">on adjusted</span>
        </div>
      </div>
    </div>
  );
}

function Fact({ big, text, small }: { big: string; text: string; small?: string }) {
  return (
    <div className="fact">
      <span className="fact-big">{big}</span>
      <span>
        {text} {small && <strong>{small}</strong>}
      </span>
    </div>
  );
}

function Legend({ items }: { items: [string, string][] }) {
  return (
    <div className="legend">
      {items.map(([name, cls]) => (
        <span key={name}>
          <i className={cls} /> {name}
        </span>
      ))}
    </div>
  );
}

function Toggle({ checked, onChange, label }: { checked: boolean; onChange: (v: boolean) => void; label: string }) {
  return (
    <label className="toggle">
      <input type="checkbox" checked={checked} onChange={(e) => onChange(e.target.checked)} />
      <span className="track" aria-hidden />
      <span className="toggle-label">{label}</span>
    </label>
  );
}

function Segmented({ label, value, onChange, options }: {
  label: string;
  value: string;
  onChange: (v: string) => void;
  options: readonly (readonly [string, string])[];
}) {
  return (
    <div className="segmented" role="group" aria-label={label}>
      <span className="seg-caption">{label}</span>
      {options.map(([v, l]) => (
        <button key={v} className={v === value ? "active" : ""} onClick={() => onChange(v)} aria-pressed={v === value}>
          {l}
        </button>
      ))}
    </div>
  );
}

function Statements({ d }: { d: Data }) {
  const [tab, setTab] = useState<keyof Data["statements"]>("profit_and_loss");
  const rows = d.statements[tab];
  const isTotal = (s: string) => /^(total|profit|net cash|cash and cash equivalents at the end)/i.test(s);
  return (
    <div className="card table-card">
      <Segmented
        label="Statement"
        value={tab}
        onChange={(v) => setTab(v as keyof Data["statements"])}
        options={[["profit_and_loss", "Profit and loss"], ["balance_sheet", "Balance sheet"], ["cash_flow", "Cash flow"]]}
      />
      <div className="table-wrap">
        <table>
          <thead>
            <tr>
              <th>Line item</th>
              <th>Note</th>
              {YEARS.map((y) => (
                <th key={y} className="num">{y}</th>
              ))}
              <th className="num">Page</th>
            </tr>
          </thead>
          <tbody>
            {rows.map((r, i) => (
              <tr key={i} className={isTotal(r.item) ? "total" : ""}>
                <td>{r.item}</td>
                <td className="muted">{r.note}</td>
                {YEARS.map((y) => (
                  <td key={y} className="num">{/earnings per share/i.test(r.item) ? `₹${r[y].toFixed(2)}` : crNum(r[y])}</td>
                ))}
                <td className="num">
                  <a href={pdfPage(d.meta.source, r.page)} target="_blank" rel="noreferrer">{r.page}</a>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <p className="caption">₹ crore, except earnings per share in rupees. Click a page number to open the prospectus at that page (Chrome and Edge jump straight to it; in other browsers, scroll to the page shown).</p>
    </div>
  );
}
