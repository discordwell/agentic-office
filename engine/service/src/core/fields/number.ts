// A number as a field shows it in its own pattern, "#,##0.00" or "#.##0,00 €" (ECMA-376 17.16.17's w:format, 17.16.4.2's
// numeric picture): the digits asked for, a mark between thousands and one before the decimals as the pattern writes
// them, and one form each for a number above, below and at nought.

interface Shape {
  readonly before: string;
  readonly after: string;
  /** Digits written at least before the decimals, and at least and at most behind them. */
  readonly whole: number;
  readonly least: number;
  readonly most: number;
  readonly thousands: string;
  readonly decimal: string;
}

/** The signs among digits: the last one marks the decimals, but one alone before three digits, which parts thousands. */
function marksOf(digits: string): { readonly thousands: string; readonly decimal: string } {
  const signs = [...digits.matchAll(/[.,'\s]/gu)];
  const last = signs.at(-1);
  if (last === undefined) return { thousands: "", decimal: "" };
  const behind = digits.length - last.index - 1;
  const kinds = new Set(signs.map((s) => s[0]));
  const parts = kinds.size === 1 && (signs.length > 1 || (behind === 3 && digits[last.index - 1] === "#") || !/[.,]/u.test(last[0]));
  return parts ? { thousands: last[0], decimal: "" } : { thousands: signs[0]?.[0] === last[0] ? "" : (signs[0]?.[0] ?? ""), decimal: last[0] };
}

function shapeOf(form: string): Shape | null {
  const bare = form.replaceAll(/'([^']*)'|"([^"]*)"/gu, (_, a?: string, b?: string) => (a ?? b ?? "").replaceAll(/[#0x]/gu, " "));
  const m = /[#0x](?:[#0x.,'\s]*[#0x])?/u.exec(bare);
  if (m === null) return null;
  const { thousands, decimal } = marksOf(m[0]);
  const [whole = "", part = ""] = decimal === "" ? [m[0]] : [m[0].slice(0, m[0].lastIndexOf(decimal)), m[0].slice(m[0].lastIndexOf(decimal) + 1)];
  const of = (s: string, signs: RegExp): number => s.match(signs)?.length ?? 0;
  return {
    before: form.slice(0, m.index).replaceAll(/['"]/gu, ""),
    after: form.slice(m.index + m[0].length).replaceAll(/['"]/gu, ""),
    whole: of(whole, /0/gu),
    least: of(part, /0/gu),
    most: of(part, /[#0x]/gu),
    thousands,
    decimal,
  };
}

/** `value` to `most` decimals, half away from nought, as its digits read: 1.005 is 1.01, though no binary number is. */
function digitsOf(value: number, most: number): readonly [whole: string, part: string] {
  const [mantissa = "0", power = "0"] = `${value}`.split("e");
  const shifted = Number(`${mantissa}e${Number(power) + most}`);
  const all = Math.floor(shifted + 0.5).toFixed(0).padStart(most + 1, "0");
  return most === 0 ? [all, ""] : [all.slice(0, -most), all.slice(-most)];
}

/** `value` as the pattern shows it; null for one with more digits than a number holds. */
export function numberShown(value: number, pattern: string): string | null {
  if (!(Math.abs(value) < 1e15)) return null;
  const [above = "", below, nought] = pattern.split(";");
  const form = value < 0 && below !== undefined ? below : value === 0 && nought !== undefined ? nought : above;
  const s = shapeOf(form);
  if (s === null) return form;
  const [whole, part] = digitsOf(Math.abs(value), s.most);
  const kept = part.replace(new RegExp(`0{0,${s.most - s.least}}$`, "u"), "");
  const digits = (whole === "0" && s.whole === 0 && kept !== "" ? "" : whole).padStart(s.whole, "0");
  const grouped = s.thousands === "" ? digits : digits.replaceAll(/\B(?=(?:\d{3})+$)/gu, s.thousands);
  const minus = value < 0 && below === undefined ? "-" : "";
  return `${minus}${s.before}${grouped}${kept === "" ? "" : `${s.decimal}${kept}`}${s.after}`;
}

const escaped = (sign: string): string => sign.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&");
const BLANK = /[\s\u00a0\u202f]+/gu;

/**
 * The number words name: in the pattern's own marks, "1.234,50 €", else as a program writes one, "1234.5". Null for
 * words that are neither, as "12,50" in a field that writes 12.50.
 */
export function numberOf(words: string, pattern: string | null): number | null {
  const s = pattern === null ? null : shapeOf(pattern.split(";")[0] ?? "");
  const bare = (t: string): string => t.replaceAll(BLANK, "");
  const [before, after] = [bare(s?.before ?? ""), bare(s?.after ?? "")];
  let text = bare(words);
  const minus = /^\(.*\)$|^[-\u2212]/u.test(text);
  text = text.replace(/^\((.*)\)$/u, "$1").replace(/^[-+\u2212]/u, "");
  if (before !== "" && text.startsWith(before)) text = text.slice(before.length);
  if (after !== "" && text.endsWith(after)) text = text.slice(0, -after.length);
  text = text.replace(/^\p{Sc}|[\p{Sc}%]$/gu, "");
  const [thousands, decimal] = [escaped(bare(s?.thousands ?? "")), escaped(s?.decimal ?? "")];
  const part = decimal === "" ? "" : `(?:${decimal}(\\d+))?`;
  const own = new RegExp(`^(\\d+|[1-9]\\d{0,2}(?:${thousands}\\d{3})+)${part}$`, "u").exec(text);
  const asked = s !== null && own !== null ? `${(own[1] ?? "").replaceAll(/\D/gu, "")}.${own[2] ?? "0"}` : /^(?:\d+(?:\.\d+)?|\.\d+)$/u.test(text) ? text : null;
  if (asked === null) return null;
  return minus ? -Number(asked) : Number(asked);
}
