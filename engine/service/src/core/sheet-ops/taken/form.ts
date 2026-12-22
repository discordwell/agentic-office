// What a number format says its number is: an amount of a currency or a unit, a percent, a plain number, a whole number
// and a fraction, a date or a time. Two codes of one family differ in their decimals alone, as "£"#,##0 and "£"#,##0.00 do.
import { formatKind } from "../../sml/index.ts";
import { parseCode, type Tok } from "../../sml/numfmt-parse.ts";

export type FormKind = "unit" | "percent" | "number" | "fraction" | "date" | "time";
export interface Form {
  readonly kind: FormKind;
  /** "£", "km": what the code writes beside its digits, with its thousands scaled off; "/8" for a code of eighths, # ?/8;
   * "" for the other kinds. */
  readonly unit: string;
  readonly code: string;
  /** Digits after the point; a fraction's digits under its line. */
  readonly decimals: number;
}

const SIGNS = /[\s()+\-]/gu;

function decimalsOf(toks: readonly Tok[]): number {
  const point = toks.findIndex((t) => t.k === "point");
  return point === -1 ? 0 : toks.slice(point).filter((t) => t.k === "digit").length;
}

/** The commas after the last digit, each a thousand the shown number is divided by. */
function scaleOf(toks: readonly Tok[]): number {
  const last = toks.findLastIndex((t) => t.k === "digit");
  return toks.slice(last + 1).filter((t) => t.k === "comma").length;
}

/** The form of a code, or null for one that shows no number of its own: General, text, literals alone. */
export function formOf(code: string): Form | null {
  const kind = formatKind(code);
  if (kind === "general" || kind === "text" || kind === "other") return null;
  const toks = parseCode(code)[0]?.toks ?? [];
  const decimals = decimalsOf(toks);
  if (kind === "date" || kind === "time" || kind === "percent")
    return { kind, unit: "", code, decimals };
  const slash = toks.findIndex((t) => t.k === "slash");
  if (slash > 0) {
    const under = toks.slice(slash + 1).flatMap((t) => (t.k === "digit" || t.k === "fixed" ? [t] : []));
    const fixed = under.map((t) => (t.k === "fixed" ? t.ch : "")).join("");
    return { kind: "fraction", unit: fixed === "" ? "" : `/${fixed}`, code, decimals: under.length };
  }
  const beside = toks
    .map((t) => (t.k === "lit" ? t.s : ""))
    .join("")
    .replace(SIGNS, "");
  const scale = ",".repeat(scaleOf(toks));
  return beside === "" && scale === ""
    ? { kind: "number", unit: "", code, decimals }
    : { kind: "unit", unit: `${beside}${scale}`, code, decimals };
}

export const sameFamily = (a: Form, b: Form): boolean => a.kind === b.kind && a.unit === b.unit;

/** Of two codes of one family the one with more decimals, so neither's are cut; the first where they have as many. */
export const finer = (a: Form, b: Form): Form => (b.decimals > a.decimals ? b : a);

/** The form shows the whole value: 21.5 in 0.0, not in 0, and 4 9/16 in # ??/??, which # ?/? shows as 4 5/9. */
export function holds(form: Form, n: number): boolean {
  const shows = (parts: number): boolean =>
    Math.abs(Math.round(n * parts) / parts - n) <= 1e-9 * Math.max(1, Math.abs(n));
  if (form.kind !== "fraction") return shows(10 ** form.decimals);
  if (form.unit !== "") return shows(Number(form.unit.slice(1)));
  return Array.from({ length: 10 ** form.decimals - 1 }, (_, k) => k + 1).some(shows);
}

/** A time's code as a length of time, which does not start again at 24 hours. */
export function lengthForm(f: Form): Form {
  const toks = parseCode(f.code)[0]?.toks ?? [];
  if (toks.some((t) => t.k === "elapsed")) return f;
  const seconds = toks.some((t) => t.k === "date" && t.unit === "s");
  return { ...f, code: seconds ? "[h]:mm:ss" : "[h]:mm" };
}
