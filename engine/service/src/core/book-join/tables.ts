// A sheet's tables kept whole while its columns and rows come and go: a table's own name, the order and number of its
// columns, its range, and a heading in every cell that names a column. Excel mends a file, and drops the table, where a
// column is called otherwise than its heading.
import { columnLetters, quoteSheet, type Area, type OpId, type SheetKey } from "@agentic-office/types";
import { printWith, tokenizeFormula } from "../formula/index.ts";
import { readStructured } from "../formula/structured.ts";
import type { HolderBook } from "../refs/index.ts";
import { rewriteAll } from "../refs/index.ts";
import { areaText, attrAt, attrSplice, childNamed, childrenNamed, removal, tokensOf } from "../refs/sheet-xml.ts";
import { formulaSites } from "../refs/parts/table-columns.ts";
import { written } from "../refs/step.ts";
import { grownSplices } from "../sheet-ops/table-grown.ts";
import { StringTable, writeCells, type CellChange } from "../sheet-write/index.ts";
import type { SheetModel, TableModel } from "../sml/index.ts";
import { elementRange, spliceXml, type XmlSplice, type XmlTokens } from "../xml/index.ts";

const OP = 0 as OpId;
const fold = (s: string): string => s.toLowerCase();

const stepped = (book: HolderBook | { readonly code: string }, what: string): HolderBook => {
  if ("code" in book) throw new Error(`the join does not write ${what}: ${JSON.stringify(book)}`);
  return book;
};
function rewritten(book: HolderBook, sheet: SheetKey, table: string, names: ReadonlyMap<string, string>, to?: string): HolderBook {
  const rw = rewriteAll(book, { kind: "rename_columns", op: OP, index: 0, sheet, table, names, keep: new Set(), ...(to === undefined ? {} : { to }) });
  return "refused" in rw ? book : stepped(written(book, rw.edits, "a table's names"), "a table's names");
}

/** The table by another name, in every formula that names it too. */
export const renamedTable = (book: HolderBook, sheet: SheetKey, from: string, to: string): HolderBook => rewritten(book, sheet, from, new Map(), to);

/** A name for a table that nothing in the book has. */
export function freeTableName(book: HolderBook, name: string, also: ReadonlySet<string>): string {
  const taken = new Set([...also, ...book.model.names.map((n) => fold(n.name)), ...book.model.sheets.flatMap((s) => s.tables.map((t) => fold(t.name)))]);
  if (!taken.has(fold(name))) return name;
  const stem = name.replace(/\d+$/u, "");
  for (let k = 2; ; k++) if (!taken.has(fold(`${stem}${k}`))) return `${stem}${k}`;
}

/** The columns `top` and on of a sheet put in another order, `order[k]` the one that came to `top + k`: those of its tables with them. */
export function draggedColumns(book: HolderBook, key: SheetKey, top: number, order: readonly number[]): HolderBook {
  const edits = (book.model.sheets.find((s) => s.key === key)?.tables ?? []).flatMap((table) => {
    const t = tokensOf(book.doc, table.part);
    const list = childNamed(t, t.root, "tableColumns");
    const els = list === undefined ? [] : childrenNamed(t, list, "tableColumn");
    const { left } = table.range;
    /** Which of its columns stands where the k-th stood; null for one from outside it. */
    const from = els.map((_, k) => { const col = order[left + k - top] ?? left + k; const own = col - left; return own >= 0 && own < els.length ? own : null; });
    if (from.every((n, k) => n === k) || from.includes(null)) return [];
    const text = (el: number): string => { const r = elementRange(t, el); return t.source.slice(r.from, r.to); };
    const splices: XmlSplice[] = els.map((el, k) => ({ ...elementRange(t, el), text: text(els[from[k] ?? k] ?? el) }));
    const filter = childNamed(t, t.root, "autoFilter");
    for (const f of filter === undefined ? [] : childrenNamed(t, filter, "filterColumn")) {
      const to = from.indexOf(Number(attrAt(t, f, "colId")?.value ?? -1));
      if (to >= 0) splices.push(attrSplice(t, f, "colId", String(to)));
    }
    return [{ part: table.part, text: spliceXml(t.source, splices) }];
  });
  return edits.length === 0 ? book : stepped(written(book, edits, "a table's columns"), "a table's columns");
}

const LETTER = /[\p{L}\p{N}_.\\]/u;
/** Whether a formula's text has the name with no letter beside it. */
function names(text: string, name: string): boolean {
  const [t, n] = [fold(text), fold(name)];
  for (let at = t.indexOf(n); at >= 0; at = t.indexOf(n, at + 1)) if (!LETTER.test(t[at - 1] ?? " ") && !LETTER.test(t[at + n.length] ?? " ") && t[at + n.length] !== "(") return true;
  return false;
}
/** Whether a formula of the book, but for those of its own columns, names the table. */
export const isTableRead = (book: HolderBook, t: TableModel): boolean =>
  formulaSites(book.model).some((s) => !s.at.startsWith(`table ${t.name}, column `) && names(s.text, t.name));

/**
 * Every formula cell that names a table which the book has not, `name`, with the cells it read there in its place, as Excel
 * writes it where a table is made a list again. `table`: as `theirs` has it, `area` its cells in the book.
 */
export function untabled(book: HolderBook, on: SheetModel, name: string, table: TableModel, area: Area): HolderBook {
  const columnAt = (column: string | null): number => table.columns.findIndex((c) => fold(c.name) === fold(column ?? ""));
  const [first, last] = [area.top + (table.header ? 1 : 0), area.bottom - (table.totals ? 1 : 0)];
  const writes: CellChange[] = [];
  for (const s of book.model.sheets)
    for (const r of s.cells.rowNumbers())
      for (const c of s.cells.row(r)) {
        if (c.formula === null || c.role !== "own" || !names(c.formula.stored, name)) continue;
        const read = tokenizeFormula(c.formula.stored);
        if (!read.ok) continue;
        const said = printWith(read.tokens, ({ prefix, target }) => {
          if (prefix !== null || target.kind !== "structured" || fold(target.table) !== fold(name)) return null;
          const of = readStructured(target.body);
          if (of === null) return null;
          const [a, b] = of.column === null ? [0, table.columns.length - 1] : [columnAt(of.column), columnAt(of.toColumn ?? of.column)];
          if (a < 0 || b < 0) return "#REF!";
          const [left, right] = [Math.min(a, b), Math.max(a, b)].map((k) => columnLetters(area.left + k)) as [string, string];
          const sheet = s.key === on.key ? "" : `${quoteSheet(on.name)}!`;
          if (of.item === "this_row") return left === right ? `${sheet}${left}${r}` : `${sheet}${left}${r}:${right}${r}`;
          const top = /^(?:all|headers)/u.test(of.item) ? area.top : of.item === "totals" ? area.bottom : first;
          const bottom = /^all$|totals$/u.test(of.item) ? area.bottom : of.item === "headers" ? area.top : last;
          return `${sheet}$${left}$${top}:$${right}$${bottom}`;
        });
        if (said !== c.formula.stored) writes.push({ at: c.at, content: { kind: "formula", stored: said } });
      }
  return writes.length === 0 ? book : stepped(written(book, writeCells(book.doc, book.model, writes, new StringTable(book.doc, book.model)), "cells for a table"), "cells for a table");
}

const headingOf = (s: SheetModel, row: number, col: number): string => {
  const c = s.cells.get(row, col);
  return c === undefined || c.formula !== null ? "" : c.input.kind === "text" ? c.input.s : c.input.kind === "number" ? String(c.input.n) : "";
};

/** The splices that give a table another range from the same first cell. */
function resized(t: XmlTokens, s: SheetModel, table: TableModel, range: Area): XmlSplice[] {
  const wide = range.right - range.left + 1;
  const at = { ...range, sheet: s.key };
  const used = new Set(table.columns.slice(0, wide).map((c) => fold(c.name)));
  const names = Array.from({ length: wide }, (_, k) => {
    const had = table.columns[k]?.name;
    if (had !== undefined) return had;
    const said = headingOf(s, range.top, range.left + k) || `Column${k + 1}`;
    let own = said;
    for (let n = 2; used.has(fold(own)); n++) own = `${said}${n}`;
    used.add(fold(own));
    return own;
  });
  if (wide >= table.columns.length) return grownSplices(t, table, at, names);
  const [list, filter] = [childNamed(t, t.root, "tableColumns"), childNamed(t, t.root, "autoFilter")];
  if (list === undefined) return [];
  return [
    attrSplice(t, t.root, "ref", areaText(range)),
    ...(filter === undefined ? [] : [attrSplice(t, filter, "ref", areaText(table.totals ? { ...range, bottom: range.bottom - 1 } : range)), ...childrenNamed(t, filter, "filterColumn").filter((f) => Number(attrAt(t, f, "colId")?.value ?? 0) >= wide).map((f) => removal(t, f))]),
    attrSplice(t, list, "count", String(wide)),
    ...childrenNamed(t, list, "tableColumn").slice(wide).map((el) => removal(t, el)),
  ];
}

/** The tables with other ranges, each from the cell it began in. */
export function resizedTables(book: HolderBook, asks: readonly { readonly sheet: SheetModel; readonly table: TableModel; readonly range: Area }[]): HolderBook {
  const edits = asks.map(({ sheet, table, range }) => { const t = tokensOf(book.doc, table.part); return { part: table.part, text: spliceXml(t.source, resized(t, sheet, table, range)) }; });
  return edits.length === 0 ? book : stepped(written(book, edits, "a table's range"), "a table's range");
}

/** Every column of a sheet's tables called what its heading says, in every formula too, and a heading of its own where one is blank or said twice. */
export function headed(given: HolderBook, key: SheetKey): HolderBook {
  let book = given;
  for (const { name } of given.model.sheets.find((s) => s.key === key)?.tables ?? []) {
    const sheet = book.model.sheets.find((s) => s.key === key);
    const table = sheet?.tables.find((t) => t.name === name);
    if (sheet === undefined || table === undefined || !table.header) continue;
    const { top, left } = table.range;
    const said = table.columns.map((_, k) => headingOf(sheet, top, left + k));
    const [names, used, writes] = [new Map<string, string>(), new Set<string>(), [] as CellChange[]];
    for (const [k, column] of table.columns.entries()) {
      const cell = sheet.cells.get(top, left + k);
      // One that a formula makes is left to whoever wrote it.
      if (cell?.formula != null) continue;
      const own = (said[k] ?? "").trim() === "" ? column.name : (said[k] ?? "");
      let want = own;
      for (let n = 2; used.has(fold(want)); n++) want = `${own}${n}`;
      used.add(fold(want));
      if (want !== said[k]) writes.push({ at: { sheet: key, row: top, col: left + k }, content: { kind: "text", s: want } });
      if (want !== column.name) names.set(fold(column.name), want);
    }
    if (writes.length > 0) {
      const strings = new StringTable(book.doc, book.model);
      const edits = writeCells(book.doc, book.model, writes, strings);
      const sst = strings.edit();
      book = stepped(written(book, [...edits, ...(sst === null ? [] : [sst])], "headings"), "headings");
    }
    if (names.size > 0) book = rewritten(book, key, name, names);
  }
  return book;
}
