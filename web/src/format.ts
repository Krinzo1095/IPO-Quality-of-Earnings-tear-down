/** The data is in Rs million; the site shows Rs crore (1 crore = 10 million), as Indian investors read it. */
export const cr = (m: number, digits = 1) =>
  `${m < 0 ? "−" : ""}₹${Math.abs(m / 10).toLocaleString("en-IN", { minimumFractionDigits: digits, maximumFractionDigits: digits })} Cr`;

// A true minus sign (−) lines up better with digits than a hyphen.
export const crNum = (m: number, digits = 1) =>
  (m / 10).toLocaleString("en-IN", { minimumFractionDigits: digits, maximumFractionDigits: digits }).replace(/^-/, "−");

export const pct = (x: number, digits = 1) => `${(x * 100).toFixed(digits)}%`;
export const mult = (x: number) => `${x.toFixed(1)}x`;
export const days = (x: number) => `${Math.round(x)} days`;

export function fmtFlag(v: number, fmt: string): string {
  switch (fmt) {
    case "pct":
      return pct(v);
    case "pp":
      return `${(v * 100).toFixed(1)} pts`;
    case "x":
      return mult(v);
    case "days":
      return days(v);
    case "inr_m":
      return cr(v);
    default:
      return String(v);
  }
}

export const pdfPage = (src: string, page: number) => `${src}#page=${page}`;
