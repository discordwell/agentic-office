// A date or time section, by Microsoft's date and time code tables: y, m, d, h, s, AM/PM and A/P, elapsed [h], [m]
// and [s], and fractions of a second. A serial counts days from the workbook's epoch: in 1900, serial 60 is Excel's
// 29 February 1900 and serial 0 shows as 1/0/1900; in 1904, serial 0 is 1 January 1904.
import { literalOf, type Tok } from "./numfmt-parse.ts";

const MONTHS = [
  "January",
  "February",
  "March",
  "April",
  "May",
  "June",
  "July",
  "August",
  "September",
  "October",
  "November",
  "December",
];
const DAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
const DAY_MS = 86_400_000;
/** 9999-12-31, the last day a format can show. */
const LAST_SERIAL = 2_958_465;

interface Civil {
  readonly y: number;
  readonly m: number;
  readonly d: number;
  /** 0 is Sunday. */
  readonly wd: number;
}

export function civilOf(days: number, date1904: boolean): Civil {
  if (date1904) {
    const t = new Date(Date.UTC(1904, 0, 1) + days * DAY_MS);
    return { y: t.getUTCFullYear(), m: t.getUTCMonth() + 1, d: t.getUTCDate(), wd: t.getUTCDay() };
  }
  const wd = (days + 6) % 7;
  if (days === 0) return { y: 1900, m: 1, d: 0, wd };
  if (days === 60) return { y: 1900, m: 2, d: 29, wd };
  const base = days < 60 ? Date.UTC(1899, 11, 31) : Date.UTC(1899, 11, 30);
  const t = new Date(base + days * DAY_MS);
  return { y: t.getUTCFullYear(), m: t.getUTCMonth() + 1, d: t.getUTCDate(), wd };
}

/** Whether the m run at k is minutes: right after an hour or right before a second (Microsoft's rule). */
export function isMinute(toks: readonly Tok[], k: number): boolean {
  for (let j = k - 1; j >= 0; j--) {
    const t = toks[j];
    if (t?.k === "date" || t?.k === "elapsed") {
      if (t.unit === "h") return true;
      break;
    }
  }
  for (let j = k + 1; j < toks.length; j++) {
    const t = toks[j];
    if (t?.k === "date" || t?.k === "elapsed") return t.unit === "s";
  }
  return false;
}

interface Moment {
  readonly civil: Civil;
  readonly h: number;
  readonly mi: number;
  readonly s: number;
  /** The fraction of a second, as `places` digits. */
  readonly sub: string;
  /** Whole hours, minutes and seconds since the epoch, for elapsed time. */
  readonly total: { readonly h: number; readonly m: number; readonly s: number };
}

function momentOf(x: number, places: number, date1904: boolean): Moment {
  const unit = 10 ** places;
  const ticks = Math.round(x * 86_400 * unit);
  const perDay = 86_400 * unit;
  const days = Math.floor(ticks / perDay);
  const rest = ticks - days * perDay;
  const secs = Math.floor(rest / unit);
  const all = Math.floor(ticks / unit);
  return {
    civil: civilOf(days, date1904),
    h: Math.floor(secs / 3600),
    mi: Math.floor(secs / 60) % 60,
    s: secs % 60,
    sub: String(rest % unit).padStart(places, "0"),
    total: { h: Math.floor(all / 3600), m: Math.floor(all / 60), s: all },
  };
}

/** A number in one digit for a run of 1, else two. */
const pad = (n: number, run: number): string =>
  run === 1 ? String(n) : String(n).padStart(2, "0");

function monthName(m: number, run: number): string {
  const name = MONTHS[m - 1] ?? "";
  return run === 3 ? name.slice(0, 3) : run === 5 ? name.charAt(0) : name;
}

type Unit = Extract<Tok, { k: "date" }>["unit"];
/** Each date or time code by its letter, for a run of `n` (Microsoft's code tables). */
const UNITS: Readonly<
  Record<Unit, (n: number, c: Moment, minute: boolean, twelve: boolean) => string>
> = {
  y: (n, c) => (n <= 2 ? pad(c.civil.y % 100, 2) : String(c.civil.y)),
  d: (n, c) => {
    if (n <= 2) return pad(c.civil.d, n);
    const name = DAYS[c.civil.wd] ?? "";
    return n === 3 ? name.slice(0, 3) : name;
  },
  h: (n, c, _, twelve) => pad(twelve ? c.h % 12 || 12 : c.h, n),
  s: (n, c) => pad(c.s, n),
  m: (n, c, minute) => {
    if (minute) return pad(c.mi, n);
    return n <= 2 ? pad(c.civil.m, n) : monthName(c.civil.m, n);
  },
};

function elapsedToken(t: Extract<Tok, { k: "elapsed" }>, c: Moment): string {
  const n = t.unit === "h" ? c.total.h : t.unit === "m" ? c.total.m : c.total.s;
  return String(n).padStart(t.n, "0");
}

/** Any other token of a date section: a literal, or a digit placeholder drawn as Excel pads it. */
function otherToken(t: Tok): string | null {
  if (t.k === "digit") return t.ch === "?" ? " " : t.ch === "#" ? "" : "0";
  return literalOf(t);
}

/** The section's text for serial x, or null when Excel would show #### or the section holds what is not drawn. */
export function renderDate(toks: readonly Tok[], x: number, date1904: boolean): string | null {
  if (x < 0 || x >= LAST_SERIAL + 1) return null;
  const places = Math.max(0, ...toks.map((t) => (t.k === "sub" ? Math.min(t.n, 3) : 0)));
  const c = momentOf(x, places, date1904);
  const twelve = toks.some((t) => t.k === "ampm");
  let out = "";
  for (const [k, t] of toks.entries()) {
    if (t.k === "date") out += UNITS[t.unit](t.n, c, t.unit === "m" && isMinute(toks, k), twelve);
    else if (t.k === "elapsed") out += elapsedToken(t, c);
    else if (t.k === "ampm") out += c.h < 12 ? t.am : t.pm;
    else if (t.k === "sub") out += `.${c.sub.slice(0, t.n)}`;
    else {
      const o = otherToken(t);
      if (o === null) return null;
      out += o;
    }
  }
  return out;
}
