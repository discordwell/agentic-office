// A number sent to an AFNumber or AFPercent field, read as decimal digits, never as a float. A single separator
// before exactly three digits that is the field's own decimal mark reads two ways ("1.240" under 1), and two
// readings are refused.

/** A number as its digits: the whole part without leading zeros, and the fraction's digits as sent. */
export interface Digits {
  readonly negative: boolean;
  readonly whole: string;
  readonly fraction: string;
}
export type NumberRead =
  | { readonly ok: true; readonly n: Digits }
  | { readonly ok: false; readonly readings: readonly Digits[] }
  | { readonly ok: false; readonly readings: readonly []; readonly why: string };

/** AFNumber's sepStyle: the decimal mark and the group mark (none for 1 and 3). */
export function marksOf(sep: 0 | 1 | 2 | 3 | 4): {
  readonly point: string;
  readonly group: string;
} {
  if (sep === 2) return { point: ",", group: "." };
  if (sep === 3) return { point: ",", group: "" };
  if (sep === 4) return { point: ".", group: "'" };
  return { point: ".", group: sep === 0 ? "," : "" };
}

const digits = (negative: boolean, whole: string, fraction: string): Digits => ({
  negative,
  whole: whole.replace(/^0+(?=\d)/u, "") || "0",
  fraction,
});

const NONE = (why: string): NumberRead => ({ ok: false, readings: [], why });

/** Groups of three after a first group of one to three digits, the first not starting with 0 unless it is "0". */
function validGroups(parts: readonly string[]): boolean {
  const [first = "", ...rest] = parts;
  if (!/^\d{1,3}$/u.test(first) || (first.length > 1 && first.startsWith("0"))) return false;
  return rest.length > 0 && rest.every((p) => /^\d{3}$/u.test(p));
}

/** The text with its sign, parentheses and currency taken off, or why it is not a number of this field. */
function bare(
  sent: string,
  currency: string | null,
): { negative: boolean; body: string } | { why: string } {
  let t = sent.trim().replace(/−/gu, "-");
  let negative = false;
  if (/^\(.*\)$/u.test(t)) {
    negative = true;
    t = t.slice(1, -1).trim();
  }
  if (t.startsWith("-")) {
    negative = !negative;
    t = t.slice(1).trim();
  }
  const symbol = /[$€£¥]/u.exec(t)?.[0] ?? null;
  if (symbol !== null) {
    if (currency !== null && !currency.includes(symbol))
      return { why: `the field shows amounts in ${currency}, not ${symbol}` };
    t = t.replace(symbol, "").trim();
  }
  if (t.startsWith("-")) {
    negative = !negative;
    t = t.slice(1).trim();
  }
  return { negative, body: t.replace(/[\s ]/gu, "") };
}

/** Two marks: the last is the decimal mark, the other groups. */
function twoMarks(negative: boolean, body: string): NumberRead {
  const last = Math.max(body.lastIndexOf("."), body.lastIndexOf(","));
  const mark = body[last] ?? ".";
  const group = mark === "." ? "," : ".";
  const head = body.slice(0, last);
  if (head.includes(mark) || !validGroups(head.split(group)))
    return NONE("its separators are not one number's");
  return { ok: true, n: digits(negative, head.replaceAll(group, ""), body.slice(last + 1)) };
}

/** One kind of mark, `c`, used once or more. */
function oneMark(negative: boolean, body: string, c: string, point: string): NumberRead {
  const parts = body.split(c);
  if (parts.length > 2) {
    return validGroups(parts)
      ? { ok: true, n: digits(negative, parts.join(""), "") }
      : NONE("its separators are not one number's");
  }
  const [whole = "", fraction = ""] = parts;
  const asGroup = validGroups(parts) ? digits(negative, `${whole}${fraction}`, "") : null;
  const asPoint = digits(negative, whole, fraction);
  if (fraction.length !== 3 || asGroup === null) return { ok: true, n: asPoint };
  return c === point ? { ok: false, readings: [asPoint, asGroup] } : { ok: true, n: asGroup };
}

/** The number a person sent, read under the field's separator style. */
export function readNumber(
  sent: string,
  sep: 0 | 1 | 2 | 3 | 4,
  currency: string | null,
): NumberRead {
  const b = bare(sent, currency);
  if ("why" in b) return NONE(b.why);
  const body = b.body.replaceAll("'", sep === 4 ? "," : "'");
  if (!/^[\d.,]+$/u.test(body) || !/\d/u.test(body)) return NONE("it is not a number");
  const hasDot = body.includes(".");
  const hasComma = body.includes(",");
  if (hasDot && hasComma) return twoMarks(b.negative, body);
  if (!hasDot && !hasComma) return { ok: true, n: digits(b.negative, body, "") };
  return oneMark(b.negative, body, hasDot ? "." : ",", marksOf(sep).point);
}

/** The digits rounded half away from zero to `decimals` places, as the field's format shows them. */
export function roundedTo(n: Digits, decimals: number): Digits {
  if (n.fraction.length <= decimals) return n;
  const up = (n.fraction[decimals] ?? "0") >= "5" ? 1n : 0n;
  const all = (BigInt(`${n.whole}${n.fraction.slice(0, decimals)}`) + up)
    .toString()
    .padStart(decimals + 1, "0");
  const cut = all.length - decimals;
  return digits(n.negative, all.slice(0, cut), all.slice(cut));
}

/** A number as JavaScript prints it ("9544.1085", "-3"), as digits; null for an exponent or anything else. */
export function printedDigits(text: string): Digits | null {
  const m = /^(-?)(\d+)(?:\.(\d+))?$/u.exec(text);
  return m === null ? null : digits(m[1] === "-", m[2] ?? "0", m[3] ?? "");
}

/** The digits as a field stores them: at least `decimals` fraction digits, with the field's decimal mark. */
export function storedNumber(n: Digits, decimals: number, point: string): string {
  const fraction = n.fraction.padEnd(Math.max(decimals, n.fraction.length), "0");
  const zero = /^0*$/u.test(`${n.whole}${fraction}`);
  const sign = n.negative && !zero ? "-" : "";
  return `${sign}${n.whole}${fraction === "" ? "" : `${point}${fraction}`}`;
}

/** The digits moved two places left: a percent sent as "50" is the fraction 0.5. */
export function hundredth(n: Digits): Digits {
  const all = `${n.whole.padStart(3, "0")}${n.fraction}`;
  const cut = all.length - n.fraction.length - 2;
  return digits(n.negative, all.slice(0, cut), all.slice(cut).replace(/0+$/u, ""));
}

/** The digits moved two places right: the fraction 0.5 shown as 50. */
export function hundredfold(n: Digits): Digits {
  const fraction = n.fraction.padEnd(2, "0");
  return digits(n.negative, `${n.whole}${fraction.slice(0, 2)}`, fraction.slice(2));
}

/** The digits as a value to send that reads one way: no group marks, and never three fraction digits alone. */
export function unambiguous(n: Digits, point: string): string {
  const fraction = n.fraction.replace(/0+$/u, "");
  const sign = n.negative ? "-" : "";
  if (fraction === "") return `${sign}${n.whole}`;
  return `${sign}${n.whole}${point}${fraction.length === 3 ? `${fraction}0` : fraction}`;
}
