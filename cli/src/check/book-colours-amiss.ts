// Rules that colour cells as a script wrote them, which Excel takes without a word, yet that colour nothing, everything, or the
// wrong cells: a share held against 50, a figure in quotation marks, a day typed bare, a rule for a row whose column
// moves along, empty rows that count as overdue, a heading, a scale with the total in it, a colour that another hides.
import { sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { relativeForm } from "@agentic-office/service/core/formula";
import { isFilled, listCells, validationAt, valueOf } from "@agentic-office/service/core/regions";
import { formatKind, type CellModel, type CellValue, type ConditionalFormat, type SheetModel, type WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, formatA1, type RangeAt } from "@agentic-office/types";
import { codeOf, workedValues } from "./book-columns.ts";
import { listed } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

type Rule = ConditionalFormat["rules"][number];
type Values = (c: CellModel | undefined) => CellValue | null;
/** What a rule holds a cell against: a figure, a text, or a day that is reckoned as the file opens. */
type Against = { readonly n: number } | { readonly s: string } | { readonly day: string };
interface Test {
  /** The cell it reads for the first cell of its range: its column, whether that is fixed, and its row. */
  readonly col: number;
  readonly isFixed: boolean;
  readonly row: number;
  readonly op: string;
  readonly to: Against;
}

/** Cells of a kind from which on a column is of that kind. */
const FEW = 3;
/** The least figure that is a share only as a whole percent. */
const WHOLE = 5;
/** Empty rows that nobody counts. */
const MANY = 500;
/** Types that give a cell its colour or bar by where its figure lies among the others. */
const SCALES: Readonly<Record<string, string>> = { colorScale: "colour scale", dataBar: "data bars", iconSet: "icons", aboveAverage: "rule on the average", top10: "rule on the top figures" };
const OPS: Readonly<Record<string, string>> = { greaterThan: ">", greaterThanOrEqual: ">=", lessThan: "<", lessThanOrEqual: "<=", equal: "=", notEqual: "<>" };
const COMPARED = /^\s*(?<fixed>\$?)(?<col>[A-Z]{1,3})\$?(?<row>\d+)\s*(?<op><=|>=|<>|<|>|=)\s*(?<to>.+?)\s*$/iu;
const BARE_DAY = /(?<![\w"'!$.])(\d{4})-(0?[1-9]|1[0-2])-(0?[1-9]|[12]\d|3[01])(?![\w"'(])/u;

const columnOf = (letters: string): number => [...letters.toUpperCase()].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
function againstOf(text: string): Against | null {
  const t = text.trim();
  if (/^-?\d+(?:\.\d+)?%?$/u.test(t)) return { n: Number(t.replace("%", "")) / (t.endsWith("%") ? 100 : 1) };
  if (/^"(?:[^"]|"")*"$/u.test(t)) return { s: t.slice(1, -1).replaceAll('""', '"') };
  return /^(?:TODAY\(\)|NOW\(\)|DATE\(\s*\d+\s*,\s*\d+\s*,\s*\d+\s*\))(?:\s*[-+]\s*\d+)?$/iu.test(t) ? { day: t } : null;
}
function comparedIn(part: string): Test | null {
  const { fixed, col, row, op, to } = COMPARED.exec(part.trim())?.groups ?? {};
  const against = to === undefined ? null : againstOf(to);
  return col === undefined || op === undefined || against === null ? null : { col: columnOf(col), isFixed: fixed === "$", row: Number(row), op, to: against };
}
/** The comparisons that all have to hold for a rule to colour; null where it asks for anything else. */
function testsOf({ type, operator, formulas: [formula = ""] }: Rule, { top, left }: RangeAt): Test[] | null {
  if (type === "cellIs") {
    const [op, to] = [OPS[operator ?? ""], againstOf(formula.replace(/^=/u, ""))];
    return op === undefined || to === null ? null : [{ col: left, isFixed: false, row: top, op, to }];
  }
  if (type !== "expression") return null;
  const text = formula.replace(/^=/u, "").trim();
  const inner = /^AND\((?<all>.*)\)$/iu.exec(text)?.groups?.["all"];
  // Commas within a call or a text part nothing.
  const parts = inner === undefined ? [text] : (inner.match(/(?:"(?:[^"]|"")*"|\([^()]*\)|[^,"()])+/gu) ?? []);
  const tests = parts.map(comparedIn);
  return tests.some((t) => t === null) ? null : tests.flatMap((t) => t ?? []);
}

const byOp = (d: number, op: string): boolean => ({ "=": d === 0, "<>": d !== 0, "<": d < 0, ">": d > 0, "<=": d <= 0, ">=": d >= 0 })[op] === true;
/** Whether a value passes, as Excel holds them: an empty cell is 0 beside a figure and "" beside a text, and any text is more than any figure. */
function passes(v: CellValue | null, { op, to }: Test): boolean {
  const isEmpty = v === null;
  if ("s" in to) {
    const s = isEmpty ? "" : v.kind === "text" ? v.s : null;
    return s === null ? byOp(-1, op) : byOp(s.toLowerCase() === to.s.toLowerCase() ? 0 : s.toLowerCase() < to.s.toLowerCase() ? -1 : 1, op);
  }
  // A day of now is some tens of thousands of days on.
  const n = "n" in to ? to.n : 30_000;
  return isEmpty ? byOp(-n, op) : v.kind === "text" ? byOp(1, op) : v.kind === "number" ? byOp(v.n - n, op) : false;
}

interface On {
  readonly model: WorkbookModel;
  readonly sheet: SheetModel;
  readonly name: string;
  readonly of: Values;
}
type Said = Pick<Finding, "seen" | "fix"> & { readonly why: string };
interface Ruled {
  readonly on: On;
  readonly range: RangeAt;
  readonly rule: Rule;
  readonly tests: readonly Test[] | null;
}

const cellsIn = ({ sheet }: On, { top, bottom }: RangeAt, col: number): CellModel[] => sheet.cells.rowNumbers().flatMap((r) => (r < top || r > bottom ? [] : (sheet.cells.get(r, col) ?? []))).filter(isFilled);
const a1 = (row: number, col: number): string => `${columnLetters(col)}${row}`;
const under = (r: RangeAt): string => formatA1({ ...r, top: r.top + 1 }, null);

/** "2031-02-01" in a formula: a sum, 2028. */
export function bareDayIn(formulas: readonly string[]): Said | null {
  const found = formulas.map((f) => BARE_DAY.exec(f.replace(/"[^"]*"/gu, '""'))).find((m) => m !== null);
  if (found == null) return null;
  const [text, y, m, d] = [found[0], ...found.slice(1).map(Number)];
  return { why: "bare day", seen: `it takes ${text} for a sum, which comes to ${(y ?? 0) - (m ?? 0) - (d ?? 0)} and is a day in 1905`, fix: `Write DATE(${y ?? 0},${m ?? 0},${d ?? 0}) for it` };
}

const lettersIn = (s: string): string => s.toLowerCase().replace(/[^\p{L}\p{N}]/gu, "");
/** Whether a word is another but for its spaces and signs or an ending: "Complete" and "Completed", "In-progress" and "In progress". */
function isNear(a: string, b: string): boolean {
  const [x, y] = [lettersIn(a), lettersIn(b)];
  const [short, long] = x.length < y.length ? [x, y] : [y, x];
  return short.length > 3 && long.startsWith(short) && long.length - short.length <= 2;
}
/** A word that no cell of the column says and that its drop-down does not offer, or that the cells write otherwise. */
function noSuchWord({ on, range, tests }: Ruled): Said | null {
  for (const { col, op, to } of tests ?? []) {
    if (op !== "=" || !("s" in to) || to.s.trim() === "") continue;
    const cells = cellsIn(on, range, col);
    const words = [...new Set(cells.flatMap((c) => { const v = on.of(c); return v?.kind === "text" ? [v.s] : []; }))];
    const [first] = cells;
    if (first === undefined || cells.length < FEW || words.length === 0 || words.some((w) => w.toLowerCase() === to.s.toLowerCase())) continue;
    const near = words.find((w) => isNear(w, to.s));
    if (near !== undefined) return { why: "word", seen: `it asks for "${to.s}", and the cells of ${columnLetters(col)} say "${near}": it colours none of these`, fix: `Write "${near}" in the rule` };
    const list = validationAt(on.sheet, first.at.row, col);
    const offered = list?.type !== "list" ? [] : (list.listValues ?? listCells(on.model, on.sheet, list).flatMap((c) => { const v = valueOf(c); return v?.kind === "text" ? [v.s] : []; })).map((w) => w.trim());
    if (offered.length > 0 && !offered.some((w) => w.toLowerCase() === to.s.toLowerCase())) return { why: "word", seen: `it asks for "${to.s}", which no cell of ${columnLetters(col)} says and their drop-down does not offer (${offered.slice(0, 6).join(", ")}): it never colours`, fix: `Ask for one of ${offered.length > 6 ? "its words" : listed(offered.map((w) => `"${w}"`))}, or offer "${to.s}" there` };
  }
  return null;
}

/** A share, 42%, held against 50, or against "80%", a text. */
function otherKind({ on, range, tests }: Ruled): Said | null {
  const [test, more] = tests ?? [];
  if (test === undefined || more !== undefined || "day" in test.to) return null;
  const cells = cellsIn(on, range, test.col);
  const figures = cells.flatMap((c) => { const v = on.of(c); return v?.kind === "number" ? [{ c, n: v.n }] : []; });
  if (figures.length < FEW || cells.length - figures.length > 1) return null;
  const all = figures.map(({ n }) => passes({ kind: "number", n }, test));
  const colours = all.every(Boolean) ? "every one" : all.some(Boolean) ? null : "none";
  if (colours === null) return null;
  if ("s" in test.to) {
    const { s } = test.to;
    if (!/^\s*-?[\d.,]+\s*%?\s*$/u.test(s)) return null;
    return { why: "text", seen: `it holds figures against "${s}", a text for its quotation marks, and any text is more than any figure: it colours ${colours}`, fix: `Write ${s.trim()} without them` };
  }
  const { n } = test.to;
  const [first] = figures;
  if (first === undefined || n < WHOLE || n > 100 || !figures.every((f) => Math.abs(f.n) <= 2 && formatKind(codeOf(on.model, f.c)) === "percent")) return null;
  return { why: "share", seen: `it holds shares against ${n}, and a cell that shows ${Number((first.n * 100).toFixed(1))}% holds ${Number(first.n.toFixed(4))}: it colours ${colours}`, fix: `Write ${n}%, or ${Number((n / 100).toFixed(4))}` };
}

/** `C2="Late"` on A2:F7: A is coloured by C, B by D, and F by a column that holds nothing. */
function alongColumns({ on, range, rule, tests }: Ruled): Said | null {
  const first = { row: range.top, col: range.left };
  if (rule.type !== "expression" || range.right === range.left || tests === null || tests.length === 0) return null;
  const moved = tests.filter((t) => !t.isFixed);
  const [one] = moved;
  if (one === undefined || moved.some((t) => t.col !== one.col) || one.col <= range.left || one.col > range.right) return null;
  const last = Math.max(0, ...on.sheet.cells.rowNumbers().flatMap((r) => on.sheet.cells.row(r).filter(isFilled).map((c) => c.at.col)));
  const by = range.right - range.left;
  if (one.col + by <= last || relativeForm(rule.formulas[0] ?? "", first) === null) return null;
  const letters = columnLetters(one.col);
  const fixed = (rule.formulas[0] ?? "").replace(new RegExp(`(?<![$A-Z"])${letters}(?=\\$?\\d)`, "giu"), `$${letters}`);
  return { why: "along", seen: `its formula, \`${rule.formulas[0] ?? ""}\`, moves along with the columns: ${columnLetters(range.left)} is coloured by ${letters}, ${columnLetters(range.left + 1)} by ${columnLetters(one.col + 1)}, and ${columnLetters(range.right)} by ${columnLetters(one.col + by)}, which is empty`, fix: `Write \`${fixed}\`` };
}

/** The empty rows under a list, which an empty cell's 0 makes overdue or low. */
function emptyRows({ on, range, rule, tests }: Ruled, others: readonly Ruled[]): Said | null {
  if (tests === null || tests.length === 0 || !tests.every((t) => t.row === range.top && passes(null, t)) || tests.every((t) => "s" in t.to || (t.op !== "<" && t.op !== "<="))) return null;
  // A rule before it for the empty cells takes them out.
  if (others.some((o) => o.rule.priority < rule.priority && /Blanks$/u.test(o.rule.type)) || others.some((o) => o.rule.formulas.some((f) => /ISBLANK|LEN\(|=\s*""/iu.test(f)))) return null;
  const rows = on.sheet.cells.rowNumbers().filter((r) => r >= range.top && r <= range.bottom && on.sheet.cells.row(r).some(isFilled));
  const last = rows.at(-1);
  if (last === undefined || rows.length < FEW || last >= range.bottom) return null;
  const [read] = tests.filter((t) => !("s" in t.to));
  const n = range.bottom - last;
  const day = read !== undefined && "day" in read.to;
  const cell = read === undefined ? "" : `${read.isFixed ? "$" : ""}${a1(range.top, read.col)}`;
  const was = rule.type === "expression" ? (rule.formulas[0] ?? "").replace(/^=/u, "") : `${cell}${read?.op ?? "<"}${rule.formulas[0] ?? ""}`;
  const mended = /^AND\(/iu.test(was) ? was.replace(/^AND\(/iu, `AND(${cell}<>"",`) : `AND(${cell}<>"",${was})`;
  return { why: "empty", seen: `it colours the ${n === 1 ? "empty row" : n > MANY ? "empty rows" : `${n} empty rows`} under the list too, ${n === 1 ? `row ${last + 1}` : n > MANY ? `from ${last + 1} on` : `${last + 1} to ${range.bottom}`}: an empty cell counts as 0, which is ${day ? "before any day" : "less"}`, fix: `Write \`${mended}\`${rule.type === "expression" ? "" : " as a rule by formula"}` };
}

/** The heading of a column of figures, a text and so more than any of them. */
function heading({ on, range, rule, tests }: Ruled): Said | null {
  const [test, more] = tests ?? [];
  const scale = SCALES[rule.type];
  if (scale !== undefined || test === undefined || more !== undefined || !("n" in test.to) || test.row !== range.top) return null;
  const [first, ...rest] = cellsIn(on, range, test.col);
  if (first === undefined || first.at.row !== range.top || on.of(first)?.kind !== "text" || first.input.kind !== "text" || !passes(on.of(first), test)) return null;
  if (rest.length < FEW || !rest.every((c) => on.of(c)?.kind === "number")) return null;
  return { why: "heading", seen: `it colours the heading "${first.input.s.trim()}" too, as any text is more than a figure`, fix: `Set it on ${under(range)}` };
}

/** A total among the figures that a scale shares its colours out by. */
function totalIn({ on, range, rule }: Ruled): Said | null {
  const scale = SCALES[rule.type];
  if (scale === undefined) return null;
  const inRange = on.sheet.cells.rowNumbers().filter((r) => r >= range.top && r <= range.bottom);
  const rows = inRange.map((r) => ({ r, cells: on.sheet.cells.row(r).filter((c) => isFilled(c) && c.at.col >= range.left && c.at.col <= range.right) })).filter(({ cells }) => cells.length > 0);
  const last = rows.at(-1);
  const adds = (c: CellModel): boolean => {
    const m = /^=?\s*(?:SUM|SUBTOTAL)\(\s*(?:9\s*,\s*|109\s*,\s*)?\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)\s*\)$/iu.exec(c.formula?.stored ?? "");
    if (m === null) return false;
    const [top, bottom] = [Number(m[2]), Number(m[4])];
    return m[1] === m[3] && columnOf(m[1] ?? "") === c.at.col && bottom < c.at.row && Math.min(bottom, range.bottom) - Math.max(top, range.top) + 1 >= FEW;
  };
  if (last === undefined || last.r !== range.bottom || !last.cells.every(adds)) return null;
  const one = last.cells.length === 1;
  return { why: "total", seen: `its ${scale} take${rule.type === "dataBar" || rule.type === "iconSet" ? "" : "s"} the total${one ? "" : "s"} in row ${last.r} for one figure among the others: ${rule.type === "dataBar" ? "that bar is full and the others are short beside it" : "it stands at the top and the others look much alike"}`, fix: `Set it on ${formatA1({ ...range, bottom: last.r - 1 }, null)}` };
}

/** A fill for 80 and more behind one for 30 and more, which takes the same cells and stands first. */
function hidden({ rule, tests }: Ruled, others: readonly Ruled[], wordsOf: (r: Rule) => string): Said | null {
  const [test, more] = tests ?? [];
  if (test === undefined || more !== undefined || !rule.fills || !("n" in test.to)) return null;
  const { op, to: { n }, col, row } = { ...test, to: test.to };
  const before = others.find((o) => {
    const [t, another] = o.tests ?? [];
    if (t === undefined || another !== undefined || !o.rule.fills || o.rule.priority >= rule.priority || !("n" in t.to) || t.col !== col || t.row !== row || t.op[0] !== op[0]) return false;
    return op.startsWith(">") ? t.to.n < n : op.startsWith("<") && op !== "<>" && t.op !== "<>" ? t.to.n > n : false;
  });
  return before === undefined ? null : { why: "hidden", seen: `its "${wordsOf(rule)}" never shows, since "${wordsOf(before.rule)}" stands before it and takes the same cells`, fix: "Put the narrower one first (in openpyxl, add it first)" };
}

function amissOn(on: On): Finding[] {
  const summaries = new Map(on.sheet.conditional.flatMap((c) => { const said = c.summary.split("; "); return c.rules.map((r, k) => [r, said.length === c.rules.length ? (said[k] ?? r.type) : r.type] as const); }));
  const all = on.sheet.conditional.flatMap((c) => c.at.flatMap((range) => c.rules.map((rule): Ruled => ({ on, range, rule, tests: testsOf(rule, range) }))));
  return all.flatMap((r): Finding[] => {
    const place = formatA1(r.range, null);
    const others = all.filter((o) => o !== r && formatA1(o.range, null) === place);
    const said = bareDayIn(r.rule.formulas) ?? otherKind(r) ?? alongColumns(r) ?? noSuchWord(r) ?? heading(r) ?? totalIn(r) ?? hidden(r, others, (x) => summaries.get(x) ?? x.type) ?? emptyRows(r, others);
    return said === null ? [] : [{ key: `colours amiss ${on.name} ${said.why} ${place} ${r.rule.type} ${r.rule.formulas.join(" ")}`, at: `sheet "${on.name}", the colour rule of ${place}`, seen: said.seen, fix: said.fix, rank: 2 }];
  });
}

export async function coloursAmiss(at: BookLook): Promise<Finding[]> {
  const { was, now } = at;
  if (!now.model.sheets.some((s) => s.conditional.length > 0)) return [];
  const worked = now.model.sheets.some((s) => s.conditional.length > 0 && s.cells.rowNumbers().some((r) => s.cells.row(r).some((c) => c.formula !== null && c.cached === null))) ? await workedValues(at) : new Map<CellModel, CellValue>();
  const names = was === null ? null : sheetsNow(was.model, now.model);
  const allIn = (model: WorkbookModel, of: Values): Finding[] => model.sheets.flatMap((sheet) => amissOn({ model, sheet, name: names?.get(sheet)?.name ?? sheet.name, of }));
  const had = new Set(was === null ? [] : allIn(was.model, (c) => (c === undefined ? null : valueOf(c))).map((f) => f.key));
  return allIn(now.model, (c) => (c === undefined ? null : (worked.get(c) ?? valueOf(c)))).filter((f) => !had.has(f.key));
}
