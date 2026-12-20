// TEXT as Excel rounds it. IronCalc 0.9.1's TEXT rounds a half to even (TEXT(2.5,"0") is 2) and drops the minus of
// some negatives (TEXT(-0.1,"0.0") is 0.1). Excel rounds half away from zero after its 15-digit step, and keeps the
// minus unless the value rounds to zero. IronCalc's ROUND rounds as Excel's does. So the engine is handed
// TEXT(ROUND(x,places),"code;-code") for a number. A code of one section that dresses digits in a currency sign or
// words, "$#,##0.00" or #,##0 "kg", is handed as its parts joined, the minus first as Excel draws a one-section code.
import { soleToken } from "../formula/calls.ts";
import { callsOf, functionName, tokenizeFormula, type Tokens } from "../formula/index.ts";
import { literalOf, parseCode } from "../sml/numfmt-parse.ts";

/**
 * One section: zeros, "00" padding a number to two digits, or #,##0, then decimals of 0, then an optional percent sign.
 * Excel's table covers these shapes.
 */
const DIGIT_CODE = /^(?:0+|#,##0)(?:\.(0+))?(%?)$/u;

/** The decimals a digit code rounds its value to, a percent's two included; null for any other code. */
export function digitPlaces(code: string): number | null {
  const m = DIGIT_CODE.exec(code);
  return m === null ? null : (m[1]?.length ?? 0) + (m[2] === "%" ? 2 : 0);
}

/** A one-section code of digits with fixed text around them: "$" and "#,##0.00" and "" for "$#,##0.00". */
interface Dressed {
  readonly before: string;
  readonly digits: string;
  readonly after: string;
}

const DIGIT_TOKENS: ReadonlySet<string> = new Set(["digit", "comma", "point", "percent"]);

/** A code's fixed text before and after a digit code, for one section, no condition; null for any other code. */
function dressedCode(code: string): Dressed | null {
  const [section, ...more] = parseCode(code);
  if (section === undefined || more.length > 0 || section.cond !== null) return null;
  const parts = ["", "", ""];
  let at = 0;
  for (const t of section.toks) {
    const digit = DIGIT_TOKENS.has(t.k);
    if (digit && at === 2) return null;
    if (digit) at = 1;
    else if (at === 1) at = 2;
    const text = t.k === "digit" ? t.ch : literalOf(t);
    if (text === null) return null;
    parts[at] += text;
  }
  const [before = "", digits = "", after = ""] = parts;
  return digitPlaces(digits) === null ? null : { before, digits, after };
}

/**
 * Excel's built-in codes of a time in whole seconds: Excel rounds the value to the second before it shows its parts,
 * and IronCalc 0.9.1 does not (07:00 stored a hair under is 6:59 to it). Handed the value rounded to the second and a
 * quarter second on, it shows Excel's text. Its "mm:ss" shows the month, and "mmss.0" shows tenths: neither is here.
 */
const TIME_CODES: ReadonlySet<string> = new Set([
  "h:mm am/pm",
  "h:mm:ss am/pm",
  "h:mm",
  "h:mm:ss",
  "m/d/yyyy h:mm",
  "[h]:mm:ss",
]);
export const timeCode = (code: string): boolean => TIME_CODES.has(code.toLowerCase());

/**
 * A code of a date's parts alone: d to dddd, m to mmmm (a month, as no hour or second stands beside it), yy or yyyy,
 * between spaces, slashes, dashes, points or commas. IronCalc 0.9.1 shows each as Excel does from 1900-03-01 on.
 */
const DATE_PART = /d{1,4}(?!d)|m{1,4}(?!m)|y{4}(?!y)|y{2}(?!y)/iu;
const DATE_CODE = new RegExp(`^(?:(?:${DATE_PART.source})[ /.,-]*)+$`, "iu");
export const dateCode = (code: string): boolean => DATE_CODE.test(code);

/** Serial 61 is 1900-03-01. Below it Excel counts from a day 0 of January 1900 and through a 29 February 1900. */
const FIRST_TRUE_SERIAL = 61;
const DAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];

/**
 * The text Excel shows for day `n` (0 to 60, as Excel counts them) in a date code, its parts worked out from `n`:
 * IronCalc 0.9.1 counts these days a day early and has no day 0, no 29 February 1900. Excel's weekday runs on through
 * them, day 1 a Sunday.
 */
function earlyDate(n: string, code: string): string {
  const day = `IF(${n}<=31,${n},${n}-31)`;
  const weekday = (len: number): string =>
    `CHOOSE(MOD(${n}+6,7)+1,${DAYS.map((d) => quoted(d.slice(0, len))).join(",")})`;
  const part: Record<string, string> = {
    d: `TEXT(${day},"0")`,
    dd: `TEXT(${day},"00")`,
    ddd: weekday(3),
    dddd: weekday(9),
    m: `IF(${n}<=31,"1","2")`,
    mm: `IF(${n}<=31,"01","02")`,
    mmm: `IF(${n}<=31,"Jan","Feb")`,
    mmmm: `IF(${n}<=31,"January","February")`,
    yy: '"00"',
    yyyy: '"1900"',
  };
  const tokens = code.match(new RegExp(`${DATE_PART.source}|.`, "giu")) ?? [];
  return tokens.map((t) => part[t.toLowerCase()] ?? quoted(t)).join("&");
}

/** Whether TEXT stores a value for this code: Excel's own digit codes, alone or dressed. */
export const workedOut = (code: string): boolean =>
  digitPlaces(code) !== null || dressedCode(code) !== null;

interface Span {
  readonly from: number;
  readonly to: number;
  readonly arg: string;
  /** The code as the formula writes it, its quotes doubled. */
  readonly code: string;
}

function spansOf(t: Tokens): Span[] {
  const out: Span[] = [];
  for (const call of callsOf(t.list)) {
    const func = t.list[call.func];
    const [value, format] = call.args;
    if (func?.kind !== "func" || functionName(func.name) !== "TEXT") continue;
    if (value === undefined || format === undefined || call.args.length !== 2) continue;
    const code = t.list[soleToken(t.list, format) ?? -1];
    if (code?.kind !== "string") continue;
    const text = t.text.slice(code.start + 1, code.end - 1);
    const first = t.list[value[0]];
    const last = t.list[value[1] - 1];
    const close = t.list[call.close];
    const plain = text.replaceAll('""', '"');
    if (!(workedOut(plain) || timeCode(plain) || dateCode(plain))) continue;
    if (first === undefined || last === undefined || close === undefined) continue;
    const arg = t.text.slice(first.start, last.end);
    out.push({ from: func.start, to: close.end, arg, code: text });
  }
  return out.sort((a, b) => a.from - b.from);
}

const quoted = (s: string): string => `"${s.replaceAll('"', '""')}"`;

/**
 * TEXT of the number `x` for the code, rounded as Excel rounds it; a dressed code as its parts joined; a date code's
 * day before 1900-03-01 as Excel counts it.
 */
function numberText(x: string, code: string): string {
  const plain = code.replaceAll('""', '"');
  if (dateCode(plain))
    return `IF(AND(${x}>=0,${x}<${FIRST_TRUE_SERIAL}),${earlyDate(`INT(${x})`, plain)},TEXT(${x},"${code}"))`;
  if (timeCode(plain))
    return `TEXT(ROUND((${x})*86400,0)/86400+1/345600,"${code}")`;
  const places = digitPlaces(plain);
  if (places !== null) return `TEXT(ROUND(${x},${places}),"${code};-${code}")`;
  const d = dressedCode(plain);
  if (d === null) return `TEXT(${x},"${code}")`;
  const r = `ROUND(${x},${digitPlaces(d.digits) ?? 0})`;
  return `IF(${r}<0,"-","")&${quoted(d.before)}&TEXT(ABS(${r}),${quoted(d.digits)})&${quoted(d.after)}`;
}

/**
 * The formula the engine computes for this stored text: each outermost TEXT with a digit code, alone or dressed, or
 * a built-in time code rounds a number first, and one with a date code works out a day before 1900-03-01 itself.
 * Text and anything else that is not a number still go to TEXT as written, and a blank too but to a date code.
 */
export function engineText(stored: string): string {
  if (!/TEXT/iu.test(stored)) return stored;
  const tokenized = tokenizeFormula(stored);
  if (!tokenized.ok) return stored;
  let out = "";
  let at = 0;
  for (const s of spansOf(tokenized.tokens)) {
    if (s.from < at) continue;
    const x = engineText(s.arg);
    // A blank is day 0 to a date code, which IronCalc 0.9.1 has not.
    const other = dateCode(s.code.replaceAll('""', '"'))
      ? `IF(ISBLANK(${x}),${numberText("0", s.code)},TEXT(${x},"${s.code}"))`
      : `TEXT(${x},"${s.code}")`;
    out += `${stored.slice(at, s.from)}IF(ISNUMBER(${x}),${numberText(x, s.code)},${other})`;
    at = s.to;
  }
  return out + stored.slice(at);
}
