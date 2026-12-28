// renderNumber: a cell value as Excel shows it under a number-format code, from Microsoft's public pages "Number
// format codes" and "Review guidelines for customizing a number format", and the General rule of ISO/IEC 29500-1
// 18.8.30 (at most 11 characters, sign aside). A code it does not draw gives notRendered, and the view then shows the
// raw value with the fact format_not_rendered. Column width is unknown here, so a "*" fill repeats nothing and "_"
// gives one space.
import type { CellValue } from "@agentic-office/contracts";
import type { NumberFormatKind } from "./model.ts";
import { AMERICAN_HABITS, inEnglish, type Habits } from "./habits.ts";
import { isMinute, renderDate } from "./numfmt-date.ts";
import { digitsOf, renderDigits, roundDigits } from "./numfmt-number.ts";
import { literalOf, parseCode, type Section, type Tok } from "./numfmt-parse.ts";

export type Rendered = { readonly shown: string } | { readonly notRendered: true };
const NOT: Rendered = { notRendered: true };

/** A tag of a language of English, [$-409]: the last two digits of its number say which language it is. */
const ENGLISH_TAG = /\[\$[^\]]*-[0-9A-F]*09\]/iu;

const parsed = new Map<string, readonly Section[]>();
function sectionsOf(code: string): readonly Section[] {
  let s = parsed.get(code);
  if (s === undefined) {
    if (parsed.size > 4096) parsed.clear();
    s = parseCode(code);
    parsed.set(code, s);
  }
  return s;
}

function trimZeros(s: string): string {
  return s.includes(".") ? s.replace(/0+$/u, "").replace(/\.$/u, "") : s;
}

/** Scientific General: the mantissa's decimals are what 11 characters leave beside the point and "E+nn". */
function scientificGeneral(d: ReturnType<typeof digitsOf>, exp: number): string {
  const e = `E${exp < 0 ? "-" : "+"}${String(Math.abs(exp)).padStart(2, "0")}`;
  const r = roundDigits({ digits: d.digits, point: d.point - exp }, 11 - 2 - e.length);
  if (r.int.length > 1) return scientificGeneral(d, exp + 1);
  return `${trimZeros(`${r.int}.${r.frac}`)}${e}`;
}

/** General: fixed point in 11 characters behind its sign, else scientific with as many digits as fit. */
export function generalText(x: number): string {
  if (x === 0) return "0";
  if (x < 0) return `-${generalText(-x)}`;
  // As a program writes it, where that fits and has no exponent.
  const plain = x >= 1e-6 && x < 1e11 ? String(x) : "";
  if (plain !== "" && plain.length <= 11) return plain;
  const d = digitsOf(x);
  const exp = d.point - 1;
  if (exp >= 11) return scientificGeneral(d, exp);
  const r = roundDigits(d, Math.max(0, 11 - Math.max(1, d.point) - 1));
  if (r.int.length > 11) return scientificGeneral(d, exp);
  const fixed = trimZeros(`${r.int === "" ? "0" : r.int}.${r.frac}`);
  // ISO/IEC 29500-1 18.8.30: below 1E-3, scientific when fixed point cannot show every significant digit.
  const significant = d.digits.replace(/0+$/u, "").length;
  const shown = fixed.replace(/^0\.?0*/u, "").replace(".", "").length;
  if (exp < -3 && shown < significant) return scientificGeneral(d, exp);
  return fixed;
}

/** A section of literals only, or literals around General, for x >= 0. */
function plainSection(toks: readonly Tok[], x: number, h: Habits): string | null {
  let out = "";
  for (const t of toks) {
    const lit = t.k === "general" ? generalText(x).replace(".", h.decimal) : literalOf(t);
    if (lit === null) return null;
    out += lit;
  }
  return out;
}

function holds(c: NonNullable<Section["cond"]>, v: number): boolean {
  switch (c.op) {
    case "<":
      return v < c.value;
    case "<=":
      return v <= c.value;
    case ">":
      return v > c.value;
    case ">=":
      return v >= c.value;
    case "=":
      return v === c.value;
    case "<>":
      return v !== c.value;
  }
}

interface Chosen {
  readonly section: Section;
  readonly minus: boolean;
}

/** Sections with conditions: the first whose condition holds, else the next section without one. */
function chooseByCondition(
  a: Section,
  b: Section | undefined,
  c: Section | undefined,
  v: number,
): Chosen | null {
  if (a.cond !== null && holds(a.cond, v)) return { section: a, minus: v < 0 };
  if (b?.cond != null && holds(b.cond, v)) return { section: b, minus: v < 0 };
  const rest = b !== undefined && b.cond === null ? b : c;
  // Inferred: a value no condition takes is drawn by the next section without a condition, with its sign.
  return rest === undefined ? null : { section: rest, minus: v < 0 && rest === c };
}

/** The section a number takes and whether a minus sign goes before it. */
function choose(sections: readonly Section[], v: number): Chosen | null {
  const [a, b, c] = sections;
  if (a === undefined) return null;
  if (a.cond !== null || b?.cond != null) return chooseByCondition(a, b, c, v);
  if (b === undefined || (sections.length === 2 && b.toks.some((t) => t.k === "at")))
    return { section: a, minus: v < 0 };
  if (v < 0) return { section: b, minus: false };
  if (v === 0 && c !== undefined && !c.toks.some((t) => t.k === "at"))
    return { section: c, minus: false };
  return { section: a, minus: false };
}

function renderSection(s: Section, x: number, date1904: boolean, h: Habits): string | null {
  const toks = s.toks;
  if (toks.some((t) => t.k === "unsupported")) return null;
  if (s.isDate) return renderDate(toks, x, date1904, h);
  if (toks.some((t) => t.k === "digit")) return renderDigits(toks, x, h);
  if (toks.length === 1 && toks[0]?.k === "at") return generalText(x).replace(".", h.decimal);
  return plainSection(toks, x, h);
}

function renderNumeric(n: number, code: string, date1904: boolean, h: Habits): Rendered {
  const sections = sectionsOf(code);
  const chosen = choose(sections, n);
  if (chosen === null) return NOT;
  const { section, minus } = chosen;
  // A date shows its serial's own sign: Excel draws #### for a negative date.
  const x = section.isDate ? n : Math.abs(n);
  const text = renderSection(section, x, date1904, h);
  if (text === null) return NOT;
  return { shown: minus && !section.isDate ? `-${text}` : text };
}

/** Text takes the fourth section, or a last section that holds @; otherwise it shows as typed. */
function renderText(s: string, code: string): Rendered {
  const sections = sectionsOf(code);
  const last = sections.at(-1);
  const section =
    sections.length >= 4
      ? sections[3]
      : last?.toks.some((t) => t.k === "at") === true
        ? last
        : undefined;
  if (section === undefined) return { shown: s };
  let out = "";
  for (const t of section.toks) {
    const lit = t.k === "at" ? s : literalOf(t);
    if (lit === null) return NOT;
    out += lit;
  }
  return { shown: out };
}

const CURRENCY = /[$€£¥¢₹₩₽]/u;

/** What a code shows a number as, by its first section. */
export function formatKind(code: string): NumberFormatKind {
  const first = sectionsOf(code)[0];
  const toks = first?.toks ?? [];
  if (toks.length === 1 && toks[0]?.k === "general") return "general";
  if (first?.isDate === true) {
    const day = toks.some(
      (t, k) =>
        t.k === "date" &&
        (t.unit === "y" || t.unit === "d" || (t.unit === "m" && !isMinute(toks, k))),
    );
    return day ? "date" : "time";
  }
  if (toks.some((t) => t.k === "digit")) {
    if (toks.some((t) => t.k === "percent")) return "percent";
    return toks.some((t) => t.k === "lit" && CURRENCY.test(t.s)) ? "currency" : "number";
  }
  return toks.some((t) => t.k === "at") ? "text" : "other";
}

/** Whether a code shows a part of a day: an hour, a second, or an elapsed time. */
export const showsHours = (code: string): boolean =>
  (sectionsOf(code)[0]?.toks ?? []).some(
    (t) => t.k === "elapsed" || (t.k === "date" && (t.unit === "h" || t.unit === "s")),
  );

/** `habits`: those of the country whose Excel shows it. */
export function renderNumber(value: CellValue, code: string, date1904: boolean, habits: Habits = AMERICAN_HABITS): Rendered {
  switch (value.kind) {
    case "bool":
      return { shown: habits.truths[value.b ? 0 : 1] };
    case "error":
      return { shown: value.e };
    case "text":
      return renderText(value.s, code);
    case "number":
      return Number.isFinite(value.n) ? renderNumeric(value.n, code, date1904, ENGLISH_TAG.test(code) ? inEnglish(habits) : habits) : NOT;
  }
}
