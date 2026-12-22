// A number on a chart's line as a person writes one: its sign, a minus or brackets round it; a currency sign or a % at
// either end; its thousands parted by commas or by spaces, three digits a group. "40, 55, 62" and "40,5" are no number:
// a comma taken out of either gives a figure nobody typed.

/** A chart's point with no value, as its series line shows it; a save also reads nothing between two `·` so. */
export const EMPTY_POINT = "(empty)";

const SPACE = "[\\s⍽]";
const DIGITS = `(?:\\d{1,3}(?:,\\d{3})+|\\d{1,2}(?:,\\d{2})+,\\d{3}|\\d{1,3}(?:${SPACE}\\d{3})+|\\d+)(?:\\.\\d*)?|\\.\\d+`;
const SIGN = "[-+−–]";
const MONEY = "[$€£¥]";
const NUMBER = new RegExp(
  `^(${SIGN})?${SPACE}*(?:(${MONEY})${SPACE}*)?(${SIGN})?(${DIGITS})(e[-+]?\\d+)?(?:${SPACE}*(%))?(?:(${SPACE}*)(${MONEY}))?$`,
  "iu",
);
const TRIM = new RegExp(`^${SPACE}+|${SPACE}+$`, "gu");

export interface ChartNumber {
  /** The figure as written: 40 for `40%`. */
  readonly n: number;
  readonly percent: boolean;
  /** The sign of money beside it, `$` before the figure or ` €` after it with the space it is written with; null for none. */
  readonly money: { readonly sign: string; readonly after: boolean } | null;
  /** How many decimals it is written with. */
  readonly places: number;
}

/** The sign of money a value is written with, on the side it stands. */
function moneyOf(m: RegExpExecArray): ChartNumber["money"] {
  const [before, space, after] = [m[2], m[7] ?? "", m[8]];
  if (before !== undefined) return { sign: before, after: false };
  return after === undefined ? null : { sign: `${space === "" ? "" : " "}${after}`, after: true };
}

/** The number `s` writes; null for a point with no value, undefined for any other words. */
export function chartNumber(s: string): ChartNumber | null | undefined {
  const t = s.replace(TRIM, "");
  if (t === "" || t === EMPTY_POINT) return null;
  const inner = /^\((.*)\)$/u.exec(t)?.[1];
  const m = NUMBER.exec(inner ?? t);
  const signs = [m?.[1], m?.[3]].filter((x) => x !== undefined);
  if (m === null || signs.length > (inner === undefined ? 1 : 0)) return undefined;
  const digits = (m[4] ?? "").replace(/[,\s⍽]/gu, "");
  const n = Number(`${digits}${m[5] ?? ""}`);
  if (!Number.isFinite(n)) return undefined;
  const minus = inner !== undefined || (signs[0] ?? "+") !== "+";
  const places = digits.split(".")[1]?.length ?? 0;
  return { n: minus && n !== 0 ? -n : n, percent: m[6] !== undefined, money: moneyOf(m), places };
}

const DECIMAL_COMMA = /^(\D*\d+),(\d{1,2}|\d{4,})(\D*)$/u;
const UNIT = /^([-+−–]?\d[\d,.]*)\s*([^\d\s,.][^\d]*)$/u;

/** Why words where a value stands are no number, with what to write. */
export function noNumberWhy(s: string): string {
  const comma = DECIMAL_COMMA.exec(s);
  if (comma !== null)
    return `is not a number: a comma parts thousands, so write ${comma[1] ?? ""}.${comma[2] ?? ""}${comma[3] ?? ""} for the decimal, or \` · \` between two values`;
  const unit = UNIT.exec(s);
  if (unit !== null && !/^[-–—/:]/u.test(unit[2] ?? ""))
    return `is not a number: write the number alone in full, and what stands beside it on the line \`number format: #,##0" ${(unit[2] ?? "").trim()}"\``;
  return "is not a number: write each value as a number, with its sign or separators if you like, ` · ` between two, and nothing between two `·` for a point with no value";
}
