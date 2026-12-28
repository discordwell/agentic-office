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

/** `value` as the pattern shows it. */
export function numberShown(value: number, pattern: string): string {
  const [above = "", below, nought] = pattern.split(";");
  const form = value < 0 && below !== undefined ? below : value === 0 && nought !== undefined ? nought : above;
  const s = shapeOf(form);
  if (s === null) return form;
  const [whole = "0", part = ""] = Math.abs(value).toFixed(s.most).split(".");
  const kept = part.replace(new RegExp(`0{0,${s.most - s.least}}$`, "u"), "");
  const digits = (whole === "0" && s.whole === 0 && kept !== "" ? "" : whole).padStart(s.whole, "0");
  const grouped = s.thousands === "" ? digits : digits.replaceAll(/\B(?=(?:\d{3})+$)/gu, s.thousands);
  const minus = value < 0 && below === undefined ? "-" : "";
  return `${minus}${s.before}${grouped}${kept === "" ? "" : `${s.decimal}${kept}`}${s.after}`;
}

/** The number words name, in the pattern's own marks or as a program writes one, "1234.5"; null for none. */
export function numberOf(words: string, pattern: string | null): number | null {
  const s = pattern === null ? null : shapeOf(pattern.split(";")[0] ?? "");
  const bare = words.trim().replaceAll(/[\s\u00a0\u202f]/gu, "");
  const plain = /^[-+]?\d+(?:\.\d+)?$/u.test(bare) && !(s?.thousands === "." && /\.\d{3}$/u.test(bare)) ? Number(bare) : null;
  if (plain !== null) return plain;
  const own = new Set([...(s?.before ?? ""), ...(s?.after ?? "")]);
  const body = [...bare].filter((c) => !own.has(c) && !/[\p{Sc}%]/u.test(c)).join("");
  const { thousands, decimal } = s === null || (s.thousands === "" && s.decimal === "") ? { thousands: ",", decimal: "." } : s;
  const taken = thousands === "" ? body : body.replaceAll(thousands, "");
  const asked = (decimal === "" ? taken : taken.replace(decimal, ".")).replaceAll(/[()+-]/gu, "");
  if (!/^(?:\d+(?:\.\d+)?|\.\d+)$/u.test(asked)) return null;
  return /^\(|-/u.test(body) ? -Number(asked) : Number(asked);
}
