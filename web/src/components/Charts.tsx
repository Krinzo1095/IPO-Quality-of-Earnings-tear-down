import { crNum } from "../format";

export interface Step {
  label: string;
  value: number;
  kind: "total" | "step";
}

/**
 * Horizontal waterfall, drawn with HTML rows so labels stay readable on phones.
 * Totals start at zero; each step floats from the running total.
 */
export function Waterfall({ steps }: { steps: Step[] }) {
  let running = 0;
  const bars = steps.map((s) => {
    if (s.kind === "total") {
      running = s.value;
      return { ...s, from: 0, to: s.value };
    }
    const from = running;
    running += s.value;
    return { ...s, from, to: running };
  });
  const max = Math.max(...bars.map((b) => Math.max(b.from, b.to)), 1);
  const pctOf = (v: number) => (v / max) * 100;

  return (
    <div className="wf" role="img" aria-label="Waterfall from reported to adjusted">
      {bars.map((b) => {
        const left = pctOf(Math.min(b.from, b.to));
        const width = Math.max(pctOf(Math.abs(b.to - b.from)), 0.4);
        const cls = b.kind === "total" ? "bar-total" : b.value < 0 ? "bar-down" : "bar-up";
        return (
          <div key={b.label} className={`wf-row ${b.kind}`}>
            <span className="wf-label">{b.label}</span>
            <span className="wf-track">
              <span className={`wf-bar ${cls}`} style={{ left: `${left}%`, width: `${width}%` }} />
            </span>
            <span className="wf-value">
              {b.kind === "step" && b.value > 0 ? "+" : ""}
              {crNum(b.value)}
            </span>
          </div>
        );
      })}
      <div className="wf-unit">₹ crore</div>
    </div>
  );
}

export interface Series {
  name: string;
  cls: string;
  values: number[];
}

/** Vertical grouped bars, one group per category. Negative values drop below the axis. */
export function GroupedBars({ categories, series }: { categories: string[]; series: Series[] }) {
  const W = 720;
  const H = 300;
  const left = 56;
  const bottom = 52;
  const top = 16;
  const all = series.flatMap((s) => s.values);
  const max = Math.max(...all, 0);
  const min = Math.min(...all, 0);
  const span = max - min || 1;
  const y = (v: number) => top + ((max - v) / span) * (H - top - bottom);
  const groupW = (W - left - 16) / categories.length;
  const barW = Math.min(44, (groupW - 32) / series.length);
  const ticks = niceTicks(min, max);

  return (
    <svg viewBox={`0 0 ${W} ${H}`} className="chart" role="img" aria-label={series.map((s) => s.name).join(", ")}>
      {ticks.map((t) => (
        <g key={t}>
          <line x1={left} x2={W - 8} y1={y(t)} y2={y(t)} className={t === 0 ? "baseline" : "grid"} />
          <text x={left - 8} y={y(t) + 4} textAnchor="end" className="tick">{crNum(t, 0)}</text>
        </g>
      ))}
      {categories.map((c, gi) => {
        const gx = left + gi * groupW + (groupW - barW * series.length - 6 * (series.length - 1)) / 2;
        return (
          <g key={c}>
            {series.map((s, si) => {
              const v = s.values[gi];
              const bx = gx + si * (barW + 6);
              return (
                <g key={s.name}>
                  <rect x={bx} y={Math.min(y(v), y(0))} width={barW} height={Math.max(Math.abs(y(v) - y(0)), 1)} rx={3} className={s.cls} />
                  <text x={bx + barW / 2} y={v >= 0 ? y(v) - 6 : y(v) + 15} textAnchor="middle" className="bar-value">
                    {crNum(v, 0)}
                  </text>
                </g>
              );
            })}
            <text x={left + gi * groupW + groupW / 2} y={H - 12} textAnchor="middle" className="cat">{c}</text>
          </g>
        );
      })}
    </svg>
  );
}

function niceTicks(min: number, max: number): number[] {
  const span = max - min;
  const raw = span / 4;
  const mag = Math.pow(10, Math.floor(Math.log10(raw)));
  const step = [1, 2, 2.5, 5, 10].map((m) => m * mag).find((s) => span / s <= 5) ?? mag * 10;
  const out: number[] = [];
  for (let t = Math.floor(min / step) * step; t <= max + 1e-9; t += step) out.push(Math.round(t * 100) / 100);
  return out;
}

/** One 100% bar per row, split into segments. */
export function StackedRows({ rows, segments }: {
  rows: { label: string; values: number[] }[];
  segments: { name: string; cls: string }[];
}) {
  const W = 720;
  const labelW = 56;
  const rowH = 44;
  const H = rows.length * rowH + 8;
  return (
    <svg viewBox={`0 0 ${W} ${H}`} className="chart" role="img" aria-label="Revenue by customer group">
      {rows.map((r, ri) => {
        const total = r.values.reduce((a, b) => a + b, 0);
        let acc = 0;
        const y = ri * rowH + 6;
        return (
          <g key={r.label}>
            <text x={0} y={y + 20} className="row-label strong">{r.label}</text>
            {r.values.map((v, si) => {
              const x0 = labelW + (acc / total) * (W - labelW);
              const w = (v / total) * (W - labelW);
              acc += v;
              return (
                <g key={si}>
                  <rect x={x0} y={y} width={Math.max(w - 2, 0)} height={rowH - 14} className={segments[si].cls} />
                  {w > 60 && (
                    <text x={x0 + 10} y={y + 20} className={si === r.values.length - 1 ? "seg-label dark" : "seg-label"}>{((v / total) * 100).toFixed(0)}%</text>
                  )}
                </g>
              );
            })}
          </g>
        );
      })}
    </svg>
  );
}
