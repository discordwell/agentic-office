// A number section: digit placeholders 0, # and ?, the decimal point, the thousands separator and scaling commas,
// percent, scientific notation and fractions, as Microsoft's "Number format codes" page describes them. The value
// is non-negative here; the section chooser in numfmt.ts owns the sign.
import { AMERICAN_HABITS, type Habits } from "./habits.ts";
import { literalOf, type Tok } from "./numfmt-parse.ts";

/** A decimal with its point after `point` digits: 15 significant digits, as Excel shows a number. */
interface Digits {
  readonly digits: string;
  readonly point: number;
}

export function digitsOf(x: number): Digits {
  if (x === 0) return { digits: "0", point: 1 };
  const [m = "0", e = "0"] = x.toExponential(14).split("e");
  return { digits: m.replace(".", ""), point: 1 + Number(e) };
}

/** Rounded half away from zero at `places` decimals: the integer digits ("" for zero) and exactly `places` more. */
export function roundDigits(
  d: Digits,
  places: number,
): { readonly int: string; readonly frac: string } {
  const n = BigInt(d.digits);
  const shift = places - d.digits.length + d.point;
  let r: bigint;
  if (shift >= 0) r = n * 10n ** BigInt(shift);
  else {
    const div = 10n ** BigInt(-shift);
    r = n / div + ((n % div) * 2n >= div ? 1n : 0n);
  }
  const s = r.toString().padStart(places + 1, "0");
  const int = s.slice(0, s.length - places).replace(/^0+/u, "");
  return { int, frac: s.slice(s.length - places) };
}

const isDigit = (t: Tok | undefined): boolean => t?.k === "digit";

const litText = (t: Tok): string => literalOf(t) ?? "";

function pad(ch: "0" | "#" | "?"): string {
  return ch === "0" ? "0" : ch === "?" ? " " : "";
}

/** Integer placeholders filled from the right; extra digits go out at the leftmost one. */
/** `grouping`: the sign that parts the thousands, or null. */
export function emitInt(toks: readonly Tok[], digits: string, grouping: string | null): string {
  const out: string[] = [];
  let di = digits.length - 1;
  let count = 0;
  const leftmost = toks.findIndex(isDigit);
  const put = (ch: string): void => {
    if (grouping !== null && count > 0 && count % 3 === 0) out.push(grouping);
    out.push(ch);
    count++;
  };
  if (leftmost === -1) for (; di >= 0; di--) put(digits.charAt(di));
  for (let k = toks.length - 1; k >= 0; k--) {
    const t = toks[k];
    if (t === undefined) continue;
    if (t.k !== "digit") {
      out.push(litText(t));
      continue;
    }
    const before = di;
    if (di >= 0) put(digits.charAt(di--));
    if (k === leftmost) for (; di >= 0; di--) put(digits.charAt(di));
    if (before < 0 && t.ch === "0") put("0");
    else if (before < 0) out.push(pad(t.ch));
  }
  return out.reverse().join("");
}

/** Decimal placeholders left to right; trailing zeros under # drop and under ? become spaces. */
export function emitDec(toks: readonly Tok[], frac: string): string {
  const holders = toks.filter(isDigit).length;
  const shown: string[] = [];
  let trimming = true;
  for (let j = holders - 1; j >= 0; j--) {
    const ch = frac.charAt(j);
    const t = toks.filter(isDigit)[j];
    const holder = t?.k === "digit" ? t.ch : "0";
    if (trimming && ch === "0" && holder !== "0") shown[j] = pad(holder);
    else {
      trimming = false;
      shown[j] = ch;
    }
  }
  let j = 0;
  return toks.map((t) => (t.k === "digit" ? (shown[j++] ?? "") : litText(t))).join("");
}

interface Scaled {
  readonly toks: readonly Tok[];
  readonly grouping: boolean;
  readonly factor: number;
}

/** Commas between integer placeholders group thousands; a comma after the last placeholder divides by 1,000. */
function scaleOf(toks: readonly Tok[]): Scaled {
  const out: Tok[] = [];
  let grouping = false;
  let factor = 1;
  let afterPoint = false;
  toks.forEach((t, k) => {
    if (t.k === "point") afterPoint = true;
    if (t.k === "percent") factor *= 100;
    if (t.k !== "comma") {
      out.push(t);
      return;
    }
    const prev = out.at(-1);
    const next = toks[k + 1];
    const numeric = prev?.k === "digit" || prev?.k === "point";
    if (numeric && isDigit(next) && !afterPoint) grouping = true;
    else if (numeric && next?.k !== "digit") factor /= 1000;
    else if (!numeric) out.push({ k: "lit", s: "," });
  });
  return { toks: out, grouping, factor };
}

function split(toks: readonly Tok[], kind: Tok["k"]): [Tok[], Tok[]] {
  const at = toks.findIndex((t) => t.k === kind);
  return at === -1 ? [[...toks], []] : [toks.slice(0, at), toks.slice(at + 1)];
}

function fixed(toks: readonly Tok[], x: number, grouping: string | null, h: Habits): string {
  const [int, dec] = split(toks, "point");
  const r = roundDigits(digitsOf(x), dec.filter(isDigit).length);
  const point = toks.some((t) => t.k === "point") ? h.decimal : "";
  return emitInt(int, r.int, grouping) + point + emitDec(dec, r.frac);
}

function scientific(toks: readonly Tok[], x: number, grouping: string | null, h: Habits): string {
  const at = toks.findIndex((t) => t.k === "exp");
  const exp = toks[at];
  const [int, dec] = split(toks.slice(0, at), "point");
  const tail = toks.slice(at + 1);
  const places = dec.filter(isDigit).length;
  const step = Math.max(1, int.filter(isDigit).length);
  const d = digitsOf(x);
  let e = x === 0 ? 0 : Math.floor((d.point - 1) / step) * step;
  let r = roundDigits({ digits: d.digits, point: d.point - e }, places);
  if (x !== 0 && r.int.length > step) {
    e += step;
    r = roundDigits({ digits: d.digits, point: d.point - e }, places);
  }
  const point = toks.slice(0, at).some((t) => t.k === "point") ? h.decimal : "";
  const zeros = tail.filter((t) => t.k === "digit" && t.ch === "0").length;
  const sign = e < 0 ? "-" : exp?.k === "exp" && exp.sign === "+" ? "+" : "";
  const letter = exp?.k === "exp" ? exp.letter : "E";
  const rest = tail
    .filter((t) => t.k !== "digit")
    .map(litText)
    .join("");
  return `${emitInt(int, r.int, grouping)}${point}${emitDec(dec, r.frac)}${letter}${sign}${String(Math.abs(e)).padStart(Math.max(1, zeros), "0")}${rest}`;
}

/** The closest fraction whose denominator has at most `width` digits; ties go to the smaller denominator. */
function closest(f: number, width: number): [number, number] {
  const max = 10 ** width - 1;
  let best: [number, number] = [Math.round(f), 1];
  let error = Math.abs(f - best[0]);
  for (let den = 2; den <= max && error > 0; den++) {
    const n = Math.round(f * den);
    const e = Math.abs(f - n / den);
    if (e < error - 1e-12) [best, error] = [[n, den], e];
  }
  return best;
}

function fraction(toks: readonly Tok[], x: number): string {
  const slash = toks.findIndex((t) => t.k === "slash");
  let numStart = slash;
  while (isDigit(toks[numStart - 1])) numStart--;
  const before = toks.slice(0, numStart);
  const numToks = toks.slice(numStart, slash);
  let denEnd = slash + 1;
  while (toks[denEnd]?.k === "digit" || toks[denEnd]?.k === "fixed") denEnd++;
  const denToks = toks.slice(slash + 1, denEnd);
  const after = toks.slice(denEnd).map(litText).join("");
  const hasWhole = before.some(isDigit);
  let whole = hasWhole ? Math.floor(x) : 0;
  const f = x - whole;
  const fixedDen = denToks[0]?.k === "fixed";
  const denText = denToks
    .map((t) => (t.k === "fixed" ? t.ch : t.k === "digit" ? t.ch : ""))
    .join("");
  let [n, den] = fixedDen
    ? [Math.round(f * Number(denText)), Number(denText)]
    : closest(f, denToks.length);
  if (hasWhole && n === den) [whole, n] = [whole + 1, 0];
  const head = hasWhole
    ? emitInt(before, whole === 0 ? "" : String(whole), null)
    : before.map(litText).join("");
  if (hasWhole && n === 0) return head + " ".repeat(numToks.length + 1 + denToks.length) + after;
  const numText = emitInt(numToks, String(n), null);
  const denShown = fixedDen
    ? denText
    : String(den) +
      denToks
        .slice(String(den).length)
        .map((t) => (t.k === "digit" ? pad(t.ch) : ""))
        .join("");
  return `${head}${numText}/${denShown}${after}`;
}

/** A section of digit placeholders for x >= 0. */
export function renderDigits(toks: readonly Tok[], x: number, h: Habits = AMERICAN_HABITS): string {
  const s = scaleOf(toks);
  const grouping = s.grouping ? h.thousands : null;
  const v = x * s.factor;
  const slash = s.toks.findIndex((t) => t.k === "slash");
  if (slash !== -1 && (s.toks[slash + 1]?.k === "digit" || s.toks[slash + 1]?.k === "fixed"))
    return fraction(s.toks, v);
  if (s.toks.some((t) => t.k === "exp")) return scientific(s.toks, v, grouping, h);
  return fixed(s.toks, v, grouping, h);
}
