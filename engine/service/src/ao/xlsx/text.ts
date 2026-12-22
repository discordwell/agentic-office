// A cell's text in a workbook's folder, and typed text read back as a value. A number shows as Excel shows it under
// its format, a date or a time as 2026-01-05, 2026-01-05 09:30 or 09:30 (the form a save takes back), a length of time
// under [h]:mm as 26:15, a formula as `=… → value`. Text that would read back as something else gets a leading ', as
// Excel's typing has it. A line break is \n; in a row line, a bar inside a value is \|.
import type { CellValue } from "@agentic-office/contracts";
import { typedLook } from "@agentic-office/contracts/marks";
import { parseA1, type ValueInput } from "@agentic-office/types";
import {
  formatCode,
  formatKind,
  renderNumber,
  type CellModel,
  type WorkbookModel,
} from "../../core/sml/index.ts";
import { unbraced } from "./braced.ts";
import { moneyOf } from "./money.ts";
import { shownWords } from "./spaces.ts";
import { typedLink } from "./typed-link.ts";
import { clockTyped, fractionText, fractionTyped, hoursText, timeOfDay } from "./typed-forms.ts";
import { plainNumber } from "./typed-number.ts";

export const ARROW = " → ";
const DAY_MS = 86_400_000;

/** A whole number as stored, else at most ten decimals with trailing zeros dropped. */
function rawText(n: number): string {
  if (Number.isInteger(n) || Math.abs(n) >= 1e15 || (Math.abs(n) < 1e-6 && n !== 0))
    return String(n);
  return n.toFixed(10).replace(/0+$/u, "").replace(/\.$/u, "");
}

const pad = (n: number): string => String(n).padStart(2, "0");

/** A serial as 2026-01-05, 2026-01-05 09:30 or 09:30, in the workbook's own date system. */
export function isoOf(n: number, date1904: boolean, timeOnly: boolean): string {
  const days = Math.floor(n);
  const secs = Math.round((n - days) * 86_400);
  const clock =
    secs === 0 && !timeOnly
      ? ""
      : `${pad(Math.floor(secs / 3600) % 24)}:${pad(Math.floor(secs / 60) % 60)}${secs % 60 === 0 ? "" : `:${pad(secs % 60)}`}`;
  if (timeOnly && days === 0) return clock;
  // Serial 1 is 1900-01-01 and serial 60 Excel's 29 February 1900, so from serial 61 on a day counts from 1899-12-30.
  const epoch = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, days < 61 ? 31 : 30);
  const d = new Date(epoch + days * DAY_MS);
  const day = `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`;
  return clock === "" ? day : `${day} ${clock}`;
}

/** A value as the folder shows it under the number format `code`. */
export function valueText(v: CellValue, code: string, date1904: boolean): string {
  if (v.kind === "number") {
    const kind = formatKind(code);
    if (kind === "date" || kind === "time")
      return hoursText(v.n, code) ?? isoOf(v.n, date1904, kind === "time");
    const r = renderNumber(v, code, date1904);
    return "shown" in r ? r.shown.trim() || rawText(v.n) : rawText(v.n);
  }
  if (v.kind === "text") return v.s;
  return v.kind === "bool" ? (v.b ? "TRUE" : "FALSE") : v.e;
}

/** A number at Excel's own precision, 15 significant digits. */
const excel = (n: number): number => Number(n.toPrecision(15));

/** The first run of digits in a shown number: "2,566,828" in "$2,566,828". */
const DIGIT_RUN = /\d[\d,]*(?:\.\d+)?/u;

/** `x` with every digit, and thousands separators when `grouped`. */
function whole(x: number, grouped: boolean): string {
  const [int = "", frac] = String(x).split(".");
  const g = grouped ? int.replace(/\B(?=(\d{3})+$)/gu, ",") : int;
  return frac === undefined ? g : `${g}.${frac}`;
}

/**
 * A typed number as the folder shows it: as Excel shows it while that holds every digit; else the stored digits in
 * the display's dress, `2,566,828.29` where #,##0 shows 2,566,828; else the stored number plain. A model copies what
 * it reads, so a rounded display would be written back as a rounded number.
 */
export function typedNumberText(n: number, code: string, date1904: boolean): string {
  const fraction = fractionText(n, code);
  if (fraction !== null) return fraction;
  const shown = valueText({ kind: "number", n }, code, date1904);
  const kind = formatKind(code);
  // Hours past those typing reads, 1151527:00 for a day of 2031 under [h]:mm, show as that day.
  if (kind === "date" || kind === "time") return clockTyped(shown) === null ? isoOf(n, date1904, kind === "time") : shown;
  const run = DIGIT_RUN.exec(shown);
  if (run === null) return shown;
  const x = excel(Math.abs(n) * (/%\)?$/u.test(shown.trimEnd()) ? 100 : 1));
  if (excel(Number(run[0].replaceAll(",", ""))) === x) return shown;
  const dressed = `${shown.slice(0, run.index)}${whole(x, run[0].includes(","))}${shown.slice(run.index + run[0].length)}`;
  const t = typedValue(dressed);
  const back = t.kind === "value" ? numberIn(t.value) : null;
  return back !== null && excel(back) === excel(n)
    ? dressed
    : String(excel(n));
}

/** The number a typed value holds, a typed percentage's too; null for any other value. */
export const numberIn = (v: ValueInput): number | null =>
  typeof v === "number" ? v : v !== null && typeof v === "object" && "number" in v ? v.number : null;

/** Decimals of a shown number's digits: 2 in "$1,234.50", 0 in "1,235". */
export const decimalsOf = (text: string): number =>
  DIGIT_RUN.exec(text)?.[0].split(".")[1]?.length ?? 0;

/** `text` with zeros after its digits up to `decimals`: "2,566,828" to "2,566,828.00", "12.5%" to "12.500%". */
export function padded(text: string, decimals: number): string {
  const run = DIGIT_RUN.exec(text);
  if (run === null) return text;
  const has = decimalsOf(run[0]);
  if (has >= decimals) return text;
  const more = `${has === 0 ? "." : ""}${"0".repeat(decimals - has)}`;
  const end = run.index + run[0].length;
  return `${text.slice(0, end)}${more}${text.slice(end)}`;
}

/** For a sheet: Excel's own display of a typed number whose folder text shows more digits, by address; else null. */
export function roundedOf(model: WorkbookModel, sheetName: string): (at: string) => string | null {
  const sheet = model.sheets.find((s) => s.name === sheetName);
  return (at) => {
    const p = parseA1(at);
    const c = p.ok ? sheet?.cells.get(p.range.top, p.range.left) : undefined;
    if (c?.input.kind !== "number") return null;
    const code = model.styles.xf(c.xf)?.code ?? "General";
    const shown = valueText(c.input, code, model.date1904);
    if (fractionText(c.input.n, code) !== null) return null;
    return typedNumberText(c.input.n, code, model.date1904) === shown ? null : shown;
  };
}

/**
 * Text that a save would read back as a number, a date, a truth value, a formula, an error, without its end spaces or
 * an arrow it ends with, or as a second cell's line after a bar.
 */
function readsAsOther(s: string): boolean {
  return (
    s.trim() !== s ||
    s.startsWith("'") ||
    s.startsWith("→") ||
    /\s→$/u.test(s) ||
    typedLook(s) !== null ||
    (s.startsWith("=") && s.length > 1) ||
    unbraced(s) !== s ||
    /^#[A-Z/0!?]+[!?A-Z0-9/]*$/u.test(s) ||
    typedValue(s).kind !== "text" ||
    linesIn(s).length > 1
  );
}

/** A cell's line, or a range's, starting right after a bar: `| B6: …`. */
const LINE_AFTER_BAR = /\|\s*[A-Za-z]{1,3}\d{1,7}(?::[A-Za-z]{1,3}\d{1,7})?:(?= |$)/uy;

/**
 * A typed text cut where a bar starts another cell's line, `Cones | B6: 3` into `Cones` and `B6: 3`; one part when it
 * holds none. A bar after \ is text, and so is one in a formula's quoted text; the value after a formula's arrow is
 * not read.
 */
function linesIn(text: string): string[] {
  const s = text.startsWith("=") ? formulaPart(text) : text;
  const parts: string[] = [];
  let [from, quoted] = [0, false];
  for (let k = 0; k < s.length; k++) {
    if (s[k] === "\\") k++;
    else if (s[k] === '"' && s.startsWith("=")) quoted = !quoted;
    else if (s[k] === "|" && !quoted) {
      LINE_AFTER_BAR.lastIndex = k;
      if (!LINE_AFTER_BAR.test(s)) continue;
      parts.push(s.slice(from, k).trim());
      from = k + 1;
    }
  }
  return [...parts, s.slice(from).trim()];
}

const listed = (xs: readonly string[]): string =>
  xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;

/** The refusal of a line that holds cells' lines after bars, naming each line to write; `lines` are those, bare. */
function oneCellALine(at: string, parts: readonly string[]): Extract<Typed, { readonly kind: "problem" }> {
  const [first = "", ...rest] = parts;
  const later = rest.map((p) => {
    const colon = p.indexOf(":", p.search(/\d/u));
    return `${p.slice(0, colon).toUpperCase()}: ${writtenPart(p.slice(colon + 1).trim())}`;
  });
  const lines = [`${at}: ${first}`, ...later].map((l) => l.trimEnd());
  const why = `a line holds one cell, so write each on a line of its own: ${listed(lines.map((l) => `"${l}"`))}. To keep the bar as text, start the text with '`;
  return { kind: "problem", why, lines };
}

export const escaped = (s: string): string =>
  s
    .replace(/\\(?=[n|])/gu, "\\\\")
    .replaceAll("\r\n", "\\n")
    .replace(/[\n\r]/gu, "\\n");
export const unescaped = (s: string): string =>
  s.replace(/\\(\\|n|\|)/gu, (_, c: string) => (c === "n" ? "\n" : c));

/** The cell's text in the folder: its constant, or its formula and the value it shows. Empty when it holds nothing. */
export function cellText(c: CellModel, model: WorkbookModel): string {
  const code = model.styles.xf(c.xf)?.code ?? "General";
  const i = c.input;
  if (i.kind === "formula") {
    const shown = c.cached === null ? "" : valueText(c.cached, code, model.date1904);
    return `${escaped(i.text)}${ARROW}${escaped(shownWords(c, model, shown))}`;
  }
  if (i.kind === "empty") return "";
  if (i.kind === "text") {
    const words = shownWords(c, model, i.s);
    return escaped(readsAsOther(words) ? `'${words}` : words);
  }
  if (i.kind === "number") return escaped(typedNumberText(i.n, code, model.date1904));
  return escaped(valueText(i, code, model.date1904));
}

/** What the cell shows, as the folder writes it: a formula's value, a constant itself. */
export function shownText(c: CellModel, model: WorkbookModel): string {
  if (c.input.kind !== "formula") return cellText(c, model);
  const code = model.styles.xf(c.xf)?.code ?? "General";
  return c.cached === null ? "" : escaped(shownWords(c, model, valueText(c.cached, code, model.date1904)));
}

export type Typed =
  | { readonly kind: "value"; readonly value: ValueInput }
  | { readonly kind: "text"; readonly value: string }
  | { readonly kind: "problem"; readonly why: string; readonly lines?: readonly string[] };

const ISO = /^(\d{4}-\d{2}-\d{2})(?:[ T](\d{1,2}:\d{2}(?::\d{2})?(?: [ap]m?)?|\d{1,2} [ap]m))?$/iu;

/** The first day a workbook holds: Excel keeps an earlier one, typed, as its words. */
const FIRST_DAY = "1900-01-01";
/** Whether a text is a day, with a time or none, before the first day a workbook holds. */
export const beforeDays = (s: string): boolean => {
  const day = ISO.exec(s.trim())?.[1];
  return day !== undefined && day < FIRST_DAY;
};

/** Text with no ' read as Excel's typing reads it: a number, 1 1/2, money, a date, a time, a truth value, else text. */
function typedValue(s: string): Typed {
  const t = s.trim();
  if (/^(true|false)$/iu.test(t)) return { kind: "value", value: t.toUpperCase() === "TRUE" };
  const iso = ISO.exec(t);
  if (iso !== null && beforeDays(t)) return { kind: "text", value: s };
  if (iso !== null) {
    const [day = t, time] = [iso[1], iso[2]];
    return {
      kind: "value",
      value: { date: time === undefined ? day : `${day}T${timeOfDay(time)}` },
    };
  }
  const n = (clockTyped(t) ?? fractionTyped(t))?.n ?? moneyOf(t) ?? plainNumber(t);
  return n === null ? { kind: "text", value: s } : { kind: "value", value: n };
}

/** A look typed round a cell's words as Word's folder writes one, `[words]{colour 808080}`, would stand in the cell. */
const lookWhy = (look: string, at: string): string =>
  `a cell's words take no look in { }, so ${look} would stand in the cell: write the words alone, and the cell's look on a line of format.md, as \`${at}: color 808080\`. To keep the signs as text, start the text with '`;

const ONE_LINK = "a cell of Excel has one link: put each in a cell of its own, or a ' before the text to keep it as typed";

/**
 * What a typed cell text writes: "" empties it, `=…` is a formula, a leading ' keeps text as text. Another cell's line
 * after a bar is refused, naming the lines to write with `at`, the cell or range the text is typed in.
 */
export function typed(text: string, at = "this cell"): Typed {
  const s = unescaped(text);
  if (s.trim() === "") return { kind: "value", value: null };
  const parts = s.startsWith("'") ? [] : linesIn(text);
  if (parts.length > 1) return oneCellALine(at, parts);
  if (s.startsWith("=")) {
    const f = formulaPart(s);
    return f.length > 1
      ? { kind: "value", value: f }
      : { kind: "problem", why: "a formula needs more than =" };
  }
  if (s.startsWith("'")) return { kind: "value", value: { text: s.slice(1) } };
  const look = typedLook(s);
  if (look !== null) return { kind: "problem", why: lookWhy(look, at) };
  return (typedLink(s)?.links ?? 0) > 1 ? { kind: "problem", why: ONE_LINK } : typedPlain(s);
}

/** What text with none of the folder's own marks reads as, with the number format its form takes: a cell of a list. */
export function typedPlain(s: string): Typed {
  const t = typedValue(s);
  if (t.kind === "value" && typeof t.value === "number") {
    const format = formOf(s.trim());
    if (format !== null) return { kind: "value", value: { number: t.value, format } };
  }
  if (t.kind === "value" && typeof t.value === "object" && t.value !== null && "date" in t.value)
    return validDate(t.value.date)
      ? t
      : { kind: "problem", why: `${s} is no date: write a date as 2026-01-05` };
  return t;
}

/**
 * The number format a number typed in a form keeps, which a cell with no number format takes, as Excel gives one:
 * 12.5% is 0.0%, (12.5%) is that with a loss in brackets, a time and a fraction take their form's (typed-forms.ts), and
 * brackets and thousands the built-in format of theirs (groupedForm). Null for a bare number; money has its own (money.ts).
 */
function formOf(s: string): string | null {
  const loss = /^\(.*%\)$/u.test(s);
  if (loss || s.endsWith("%")) {
    const decimals = decimalsOf(s);
    const code = decimals === 0 ? "0%" : `0.${"0".repeat(decimals)}%`;
    return loss ? `${code}_);\\(${code}\\)` : code;
  }
  return (clockTyped(s) ?? fractionTyped(s))?.format ?? groupedForm(s);
}

const NO_FORMATS: ReadonlyMap<number, string> = new Map();

/**
 * ECMA-376's built-in format a number typed in brackets or with thousands separators takes, its decimals or none:
 * (1,200) is 37 or 39, 1,500 is 3, 1,500.50 is 4. Null for neither.
 */
function groupedForm(s: string): string | null {
  const [bracket, thousands] = [/^\(.*\)$/u.test(s), /\d,\d{3}/u.test(s)];
  if (!bracket && !thousands) return null;
  const decimals = decimalsOf(s) > 0;
  return formatCode(bracket ? (decimals ? 39 : 37) : decimals ? 4 : 3, NO_FORMATS);
}

/** Whether a day, or a day and a time, `2026-01-05T09:30`, is one of the calendar and of a clock. */
function validDate(iso: string): boolean {
  const [y, m, d] = iso.slice(0, 10).split("-").map(Number);
  const [h = 0, min = 0, sec = 0] = iso.slice(11).split(":").map(Number);
  const day = new Date(Date.UTC(y ?? 0, (m ?? 1) - 1, d ?? 1));
  return day.getUTCMonth() === (m ?? 1) - 1 && day.getUTCDate() === d && h < 24 && min < 60 && sec < 60;
}

/** A formula's text before its ` → value`, the arrow outside any quoted string. */
export function formulaPart(s: string): string {
  let quoted = false;
  for (let k = 0; k < s.length; k++) {
    if (s[k] === '"') quoted = !quoted;
    else if (!quoted && s[k] === "→" && s[k - 1] === " ") return s.slice(0, k - 1).trimEnd();
  }
  return s.trimEnd();
}

/** A cell text with the value after its arrow left off: what a save compares and writes. */
export const writtenPart = (text: string): string =>
  text.startsWith("=") ? formulaPart(text) : text.startsWith("→") ? "→" : text;
