// What a number format says its number is: an amount of a currency or a unit, a percent, a plain number, a date or a
// time. Two codes of one family differ in their decimals alone, as "£"#,##0 and "£"#,##0.00 do.
import { formatKind } from "../../sml/index.ts";
import { parseCode, type Tok } from "../../sml/numfmt-parse.ts";

export type FormKind = "unit" | "percent" | "number" | "date" | "time";
export interface Form {
  readonly kind: FormKind;
  /** "£", "km": what the code writes beside its digits, with its thousands scaled off; "" for the other kinds. */
  readonly unit: string;
  readonly code: string;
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

/** A time's code as a length of time, which does not start again at 24 hours. */
export function lengthForm(f: Form): Form {
  const toks = parseCode(f.code)[0]?.toks ?? [];
  if (toks.some((t) => t.k === "elapsed")) return f;
  const seconds = toks.some((t) => t.k === "date" && t.unit === "s");
  return { ...f, code: seconds ? "[h]:mm:ss" : "[h]:mm" };
}
