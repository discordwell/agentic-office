// What Excel is known to repair or take out as it opens a workbook whose parts all read well, as other programs write
// them too: a table with numbers for headings, or over a merge, another table or the sheet's own filter; two validations
// on one cell, or one whose formula Excel does not take there; a formula with semicolons or one never closed; a sheet, a
// table or a name called as none may be. Lists that stand twice and ids used twice are core/opc's excel-stops.ts.
import { formatA1, parseA1, type Area, type RangeAt } from "@agentic-office/types";
import { tokenizeFormula } from "../../core/formula/index.ts";
import type { Token } from "../../core/formula/syntax.ts";
import { valueOf } from "../../core/regions/index.ts";
import type { SheetModel, TableModel, Validation, WorkbookModel } from "../../core/sml/index.ts";
import type { BookRead } from "./book-things.ts";
import type { Finding } from "./things.ts";

/** Cells and names a line gives; past this many the rest are counted. */
const NAMED = 3;
const a1 = (a: Area): string => formatA1(a, null);
const cellAt = (row: number, col: number): string => a1({ top: row, bottom: row, left: col, right: col });
const some = (xs: readonly string[]): string => {
  const [last, more] = [xs.slice(0, NAMED), xs.length - NAMED];
  return more > 0 ? `${last.join(", ")} and ${more} more` : last.length < 2 ? last.join("") : `${last.slice(0, -1).join(", ")} and ${last.at(-1) ?? ""}`;
};
const on = (s: SheetModel, cells: readonly string[]): string => `sheet "${s.name}", ${some(cells)}`;
const finding = (key: string, at: string, seen: string, fix: string): Finding => ({ key: `repaired ${key}`, at, seen, fix, rank: 0 });
const crossed = (a: Area, b: Area): Area | null => {
  const [top, bottom] = [Math.max(a.top, b.top), Math.min(a.bottom, b.bottom)];
  const [left, right] = [Math.max(a.left, b.left), Math.min(a.right, b.right)];
  return top <= bottom && left <= right ? { top, bottom, left, right } : null;
};

/** Q1, R1C1, R or C: a formula reads it as a cell. */
const asCell = (name: string): boolean => /^(?:R\d*(?:C\d*)?|C)$/iu.test(name) || parseA1(name).ok;

function headings(s: SheetModel, t: TableModel): Finding[] {
  if (!t.header) return [];
  const row = t.range.top;
  const of = (kind: "number" | "empty") =>
    t.columns.flatMap(({ name }, k) => {
      const c = s.cells.get(row, t.range.left + k);
      const held = c === undefined ? null : valueOf(c);
      const is = held === null ? (c?.formula == null ? "empty" : null) : held.kind;
      return is === kind ? [{ cell: cellAt(row, t.range.left + k), name }] : [];
    });
  const [numbers, empty] = [of("number"), of("empty")];
  const lost = "Excel takes out a table whose headings are not its columns' names as text";
  const say = (xs: typeof numbers, seen: string, fix: { readonly one: string; readonly many: string }): Finding[] =>
    xs.length === 0 ? [] : [finding(`headings ${t.name} ${xs[0]?.name ?? ""}`, on(s, xs.map((x) => x.cell)), `${seen}, and ${lost}`, `${xs.length === 1 ? fix.one : fix.many}: ${some(xs.map((x) => `"${x.name}"`))}`)];
  return [
    ...say(numbers, `the table ${t.name} has ${numbers.length === 1 ? "a number for a heading" : "numbers for headings"} there`, { one: "Write it as text", many: "Write them as text" }),
    ...say(empty, `the table ${t.name} has no heading there`, { one: "Write the name the table gives its column", many: "Write the names the table gives its columns" }),
  ];
}

/** What a table lies over that Excel takes under none: another table, a merge, the sheet's own filter. */
function under(s: SheetModel, t: TableModel): Finding[] {
  const at = on(s, [a1(t.range)]);
  const later = s.tables.slice(s.tables.indexOf(t) + 1).find((x) => crossed(x.range, t.range) !== null);
  const merge = s.merges.find((m) => crossed(m, t.range) !== null);
  const filter = s.autoFilter !== null && crossed(s.autoFilter, t.range) !== null ? s.autoFilter : null;
  return [
    ...(later === undefined ? [] : [finding(`tables ${t.name} ${later.name}`, at, `the tables ${t.name} and ${later.name} share cells, and Excel repairs the file over it`, "Give each table cells of its own")]),
    ...(merge === undefined ? [] : [finding(`merged ${t.name}`, at, `the table ${t.name} has merged cells in it, ${a1(merge)}, and Excel repairs the file over it`, "Unmerge them")]),
    ...(filter === null ? [] : [finding(`filter ${t.name}`, at, `the sheet's own filter on ${a1(filter)} lies over the table ${t.name}, and Excel repairs the file over it`, "Take the sheet's filter off: the table has filter buttons of its own")]),
  ];
}

/** The cells two of the sheet's validations share, each pair once, found from the top down. */
function shared(validations: readonly Validation[]): Area[] {
  const areas = validations.flatMap((v, k) => (v.from === "main" ? v.at.map((area) => ({ k, area })) : []));
  const out: Area[] = [];
  let open: typeof areas = [];
  for (const x of areas.toSorted((a, b) => a.area.top - b.area.top)) {
    open = open.filter((y) => y.area.bottom >= x.area.top);
    for (const y of open) {
      const both = y.k === x.k ? null : crossed(x.area, y.area);
      if (both !== null) out.push(both);
    }
    open.push(x);
  }
  return out;
}

const OPERAND_ENDS = new Set<Token["kind"]>(["ref", "close"]);
const OPERAND_STARTS = new Set<Token["kind"]>(["ref", "func", "open"]);

/** The construct Excel's validations take none of, in a formula that reads well; null for none. */
function refusedIn(formula: string): string | null {
  const read = tokenizeFormula(formula);
  if (!read.ok) return null;
  const { text, list } = read.tokens;
  /** For each parenthesis open, whether it holds a function's arguments. */
  const calls: boolean[] = [];
  for (const [i, t] of list.entries()) {
    const [last, next] = [list[i - 1], list[i + 1]];
    if (t.kind === "open") calls.push(last?.kind === "func");
    else if (t.kind === "close") calls.pop();
    else if (t.kind === "brace_open") return "typed values in braces";
    else if (t.kind === "op" && text.slice(t.start, t.end) === ":") return "a range made of other than two plain cells";
    else if (t.kind === "comma" && calls.at(-1) !== true) return "two ranges joined by a comma";
    else if (t.kind === "space" && last !== undefined && next !== undefined && OPERAND_ENDS.has(last.kind) && OPERAND_STARTS.has(next.kind))
      return "two ranges crossed by a space";
  }
  return null;
}

/** The characters a typed list of choices may have in all. */
const TYPED_MOST = 255;

function validations(s: SheetModel): Finding[] {
  const both = shared(s.validations);
  const [first] = both;
  const clash =
    first === undefined
      ? []
      : [finding(`validations ${s.name} ${a1(first)}`, on(s, both.map(a1)), "two validations hold the same cells, and Excel may take every drop-down of the sheet out over it", "Take these cells out of one of the two ranges")];
  const criteria = s.validations.flatMap((v): Finding[] => {
    const at = on(s, v.at.map(a1));
    const key = `criteria ${s.name} ${v.at.map(a1).join(" ")}`;
    if (v.listValues !== null)
      return v.listValues.join(",").length <= TYPED_MOST
        ? []
        : [finding(key, at, `its drop-down types out more than ${TYPED_MOST} characters of choices, and Excel takes such a list out`, "Write the choices in cells and let the list read those")];
    const why = [v.formula1, v.formula2 ?? ""].map(refusedIn).find((x) => x !== null);
    return why == null ? [] : [finding(key, at, `its validation reads ${why}, and Excel takes such a validation out`, "Give that formula a name in the workbook and let the validation read the name")];
  });
  return [...clash, ...criteria];
}

/** What a formula's text has that no file's formula has, in words; null where it reads well or only this reader cannot read it. */
function broken(formula: string): { readonly seen: string; readonly fix: string } | null {
  const read = tokenizeFormula(formula);
  if (read.ok) return null;
  if (read.why === "a ; outside an array") return { seen: "parts its arguments with ;", fix: "Write it with commas, as a file holds a formula in every language" };
  const open = ["a ) with no (", "an unclosed ( or {", "a } with no {", "an unclosed string"].includes(read.why);
  return open ? { seen: "does not close what it opens, or closes more", fix: "Write the whole formula" } : null;
}

function formulas(s: SheetModel): Finding[] {
  const by = new Map<string, { readonly fix: string; readonly text: string; readonly cells: string[] }>();
  const add = (cell: string, text: string): void => {
    const why = broken(text);
    if (why === null) return;
    const held = by.get(why.seen) ?? { fix: why.fix, text, cells: [] };
    held.cells.push(cell);
    by.set(why.seen, held);
  };
  for (const row of s.cells.rowNumbers())
    for (const c of s.cells.row(row)) if (c.formula !== null && !c.formula.parsed && c.formula.stored !== "" && c.formula.storage !== "shared_follower") add(cellAt(row, c.at.col), c.formula.stored);
  for (const rule of [...s.conditional.flatMap((c) => c.rules.map((r) => ({ at: c.at, formulas: r.formulas }))), ...s.validations.map((v) => ({ at: v.at, formulas: v.listValues === null ? [v.formula1, v.formula2 ?? ""] : [] }))])
    for (const f of rule.formulas) if (f !== "") add(rule.at.map(a1).join(" "), f);
  return [...by].map(([seen, { fix, text, cells }]) =>
    finding(`formula ${s.name} ${cells[0] ?? ""} ${seen}`, on(s, cells), `a formula there ${seen}, \`=${text.slice(0, 80)}\`, and Excel takes such a formula out`, fix),
  );
}

/** Excel's own limits for a sheet's name. */
const LONGEST = 31;
function sheetNamed(s: SheetModel): Finding[] {
  const marks = /[[\]:*?/\\]/u.exec(s.name)?.[0] ?? (/^'|'$/u.test(s.name) ? "'" : null);
  const why = s.name.trim() === "" ? "is empty" : s.name.length > LONGEST ? `has ${s.name.length} characters, and Excel takes ${LONGEST}` : marks === null ? null : `has a ${marks} in it, which Excel takes in no sheet's name`;
  return why === null ? [] : [finding(`sheet ${s.name}`, `sheet "${s.name}"`, `its name ${why}, so it is renamed as the file opens`, "Give it another name, in the formulas that name it too")];
}

/** What Excel takes for a name: a letter, _ or \\ first, then letters, figures, dots and _. */
const NAME = /^[\p{L}_\\][\p{L}\p{M}\p{N}._\\?]*$/u;

function named(m: WorkbookModel): Finding[] {
  const tables = m.sheets.flatMap((s) => s.tables.filter((t) => asCell(t.name)).map((t) => ({ at: on(s, [a1(t.range)]), what: "the table", name: t.name })));
  const names = m.names.flatMap((n) => (n.builtin === null && !n.hidden && (!NAME.test(n.name) || asCell(n.name)) ? [{ at: "the workbook's names", what: "the name", name: n.name }] : []));
  return [...tables, ...names].map(({ at, what, name }) =>
    finding(`name ${name}`, at, `${what} "${name}" ${asCell(name) ? "reads as a cell" : /\s|^\d/u.test(name) ? "holds a space or starts with a digit" : "holds a mark that no name may"}, and Excel repairs the file over it`, `Call it ${asCell(name) ? `${name}_` : name.trim().replace(/[^\p{L}\p{M}\p{N}._]+/gu, "_").replace(/^(?=[\d.])/u, "_")} or the like, in the formulas that name it too`),
  );
}

/** What Excel repairs or takes out as it opens the workbook. */
export const repairedIn = ({ model }: BookRead): Finding[] => [
  ...model.sheets.flatMap((s) => [...sheetNamed(s), ...s.tables.flatMap((t) => [...headings(s, t), ...under(s, t)]), ...validations(s), ...formulas(s)]),
  ...named(model),
];
