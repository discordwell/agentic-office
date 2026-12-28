// The cells holder: on the changed sheet every <row r> and <c r> at or past the line is renumbered and a deleted
// line's rows or cells are dropped, so the rows above keep their bytes; and every formula on every sheet goes through
// the formula shifter and rule 6. A shared follower holds no text: its master's moves, and expand.ts has already
// given its own formula to each member of a group the change would not keep whole. A sheet rename prints every
// formula that names the sheet with its new name; a sheet delete names every formula that reads the sheet as a broken
// reference.
import { quoteSheet, type CellAt, type SheetKey } from "@agentic-office/types";
import type { CellRows, SheetModel } from "../sml/index.ts";
import { addressAt, labelOf } from "../sheet-ops/context.ts";
import { shownFormula } from "../formula/index.ts";
import type { XmlSplice, XmlTokens } from "../xml/index.ts";
import { resized, shiftStored, siteOf, type FormulaShift } from "./formulas.ts";
import {
  attrAt,
  attrRemoval,
  attrSplice,
  cellText,
  removal,
  rowsOf,
  sheetDataOf,
  textOf,
  textSplice,
  tokensOf,
  type CellEl,
  type RowEl,
} from "./sheet-xml.ts";
import { isUnreached, rowsAsked } from "./unreached.ts";
import { isDeleted, shiftLine, shiftSpan } from "./span.ts";
import { formulaUnparsed, threeD } from "./refusals.ts";
import { namesSheet, tableSheets, tabFormula, tabName } from "./parts/sheet-change.ts";
import {
  EditsBuilder,
  type AnyChange,
  type HolderBook,
  type HolderChange,
  type HolderResult,
  type ReferenceHolder,
  type RewrittenCell,
  type TabChange,
} from "./types.ts";

interface SheetPass {
  readonly book: HolderBook;
  readonly sheet: SheetModel;
  readonly t: XmlTokens;
  readonly c: HolderChange;
  readonly edited: boolean;
  readonly out: EditsBuilder;
  readonly splices: XmlSplice[];
}

/** Functions whose value depends on the cell's own place or reads cells no static graph knows. */
const PLACED: ReadonlySet<string> = new Set(["ROW", "COLUMN", "CELL", "OFFSET", "INDIRECT"]);

const isShared = (t: XmlTokens, el: number): boolean => attrAt(t, el, "t")?.value === "s";

/** A delete takes the element: count its shared string, and drop it. */
function drop(p: SheetPass, el: number, cells: readonly CellEl[]): void {
  p.splices.push(removal(p.t, el));
  p.out.strings += cells.filter((c) => isShared(p.t, c.el)).length;
}

/** The reference as the receipt prints it: with its sheet when the formula names none. */
const readsText = (p: SheetPass, ref: string): string =>
  ref.includes("!") ? ref : `${quoteSheet(p.sheet.name)}!${ref}`;

/** A cell's formula through the change; a refusal when the shifter cannot read it, or the change cuts a 3D span. */
function formula(p: SheetPass, cell: CellEl, now: CellAt): string | null {
  const f = cell.f;
  if (f === undefined || attrAt(p.t, f, "t")?.value === "dataTable") return null;
  const body = textOf(p.t, f);
  if (body === null || body.text === "") return follower(p, cell, now);
  const at: CellAt = { sheet: p.sheet.key, row: cell.row, col: cell.col };
  if (p.c.keep?.has(`${String(at.sheet)}!${at.row},${at.col}`) === true) return null;
  const r = shiftStored(body.text, siteOf(p.book.model, p.sheet.key), p.c, cell.row);
  const where = addressAt(p.book.model, at);
  if (!r.ok) {
    const named = body.text.toLowerCase().includes(changedName(p).toLowerCase());
    if (r.why === "three_d_reference") return `three_d:${where}: =${shownFormula(body.text)}`;
    return p.edited || named ? `unparsed:${where}` : null;
  }
  for (const ref of r.broken)
    p.out.broken.push({
      at: where,
      formula: `=${shownFormula(body.text)}`,
      reads: readsText(p, ref),
      label: labelOf(p.book.model, p.sheet, at),
    });
  record(p, cell, now, body, body.text, r);
  return null;
}

/** A shared follower holds no text, so nothing is spliced: it follows its master's. A group expand.ts keeps shared
 * shifts alike in every member, so the follower is recorded as its own formula would be: a seed, or grown. */
function follower(p: SheetPass, cell: CellEl, now: CellAt): null {
  const f = p.sheet.cells.get(cell.row, cell.col)?.formula;
  if (f?.storage !== "shared_follower" || f.stored === "") return null;
  const r = shiftStored(f.stored, siteOf(p.book.model, p.sheet.key), p.c, cell.row);
  if (r.ok) record(p, cell, now, null, f.stored, r);
  return null;
}

type Body = { readonly text: string; readonly from: number; readonly to: number };

/** What the effect and recalculation take from a shifted formula, and for one with its own text, its splice and the
 * receipt's line. */
function record(
  p: SheetPass,
  cell: CellEl,
  now: CellAt,
  body: Body | null,
  stored: string,
  r: Extract<FormulaShift, { ok: true }>,
): void {
  const moved = now.row !== cell.row || now.col !== cell.col;
  const positional = (p.sheet.cells.get(cell.row, cell.col)?.formula?.functions ?? []).some((f) =>
    PLACED.has(f),
  );
  if (!r.changed) {
    if (moved && positional) p.out.cells.push({ at: now, stored, grown: false, seed: false, placed: true });
    return;
  }
  const landed = addressAt(p.book.model, now);
  const seed = r.grown || resized(stored, r.text);
  p.out.cells.push({ at: now, stored: r.text, grown: r.grown, seed, placed: positional });
  if (body !== null) {
    p.splices.push(textSplice(body, r.text));
    p.out.rewrites.push({
      at: landed,
      holder: "cells",
      now: `=${shownFormula(r.text)}`,
      where: null,
    });
  }
  if (r.grown)
    p.out.widened.push({
      at: landed,
      from: `=${shownFormula(r.plain)}`,
      to: `=${shownFormula(r.text)}`,
      cell: now,
    });
}

function changedName(p: SheetPass): string {
  return p.book.model.sheets.find((s) => s.key === p.c.sheet)?.name ?? "";
}

/** A row's spans "1:9" through a column change; removed when the change takes every column of it. */
function spans(p: SheetPass, row: RowEl): XmlSplice | null {
  const a = attrAt(p.t, row.el, "spans");
  const m = a === null ? null : /^(\d+):(\d+)$/u.exec(a.value);
  if (a === null || m === null) return null;
  const s = shiftSpan(Number(m[1]), Number(m[2]), { ...p.c, grow: null });
  if (s === null) return attrRemoval(p.t, row.el, "spans");
  const next = `${s[0]}:${s[1]}`;
  return next === a.value ? null : attrSplice(p.t, row.el, "spans", next);
}

/** One row: renumbered or dropped, its cells renumbered or dropped, each formula shifted. Problems found, if any. */
function rowPass(p: SheetPass, row: RowEl, problems: string[]): void {
  const rows = p.edited && p.c.axis === "row";
  const cols = p.edited && p.c.axis === "col";
  if (rows && isDeleted(p.c, row.row)) return drop(p, row.el, row.cells);
  const r = rows ? (shiftLine(row.row, p.c) ?? row.row) : row.row;
  if (r !== row.row) p.splices.push(attrSplice(p.t, row.el, "r", String(r)));
  if (cols) {
    const s = spans(p, row);
    if (s !== null) p.splices.push(s);
  }
  for (const cell of row.cells) {
    if (cols && isDeleted(p.c, cell.col)) {
      drop(p, cell.el, [cell]);
      continue;
    }
    const col = cols ? (shiftLine(cell.col, p.c) ?? cell.col) : cell.col;
    if (r !== row.row || col !== cell.col)
      p.splices.push(attrSplice(p.t, cell.el, "r", cellText(r, col)));
    const problem = formula(p, cell, { sheet: p.sheet.key, row: r, col });
    if (problem !== null) problems.push(problem);
  }
}

function rewriteCells(book: HolderBook, c: HolderChange): HolderResult {
  const out = new EditsBuilder();
  const problems: string[] = [];
  for (const sheet of book.model.sheets) {
    if (sheet.kind !== "worksheet" || sheet.part === null) continue;
    const edited = sheet.key === c.sheet;
    const isReached = (x: CellRows): boolean => !isUnreached(x, sheet.key, [c]);
    if (!sheet.cells.parts.some(isReached)) continue;
    const t = tokensOf(book.doc, sheet.part);
    const p: SheetPass = { book, sheet, t, c, edited, out, splices: [] };
    for (const row of rowsAsked(book.doc, sheet, t, isReached)) rowPass(p, row, problems);
    out.spliceAll(sheet.part, p.splices);
  }
  return refusedFor(c, problems) ?? out.done();
}

const holdsFormulas = (sheet: SheetModel): boolean => sheet.cells.parts.some((p) => (p.columns === undefined ? p.rowNumbers().some((r) => p.row(r).some((x) => x.formula !== null)) : p.columns.formulas.size > 0));

/** Whether a tab change leaves #REF! where a formula names what goes. */
const breaks = (c: TabChange): boolean => (c.kind === "delete_sheet" ? c.breaks === true : c.kind === "rename_columns" && c.gone !== undefined);
/** A formula cell that lost what it named: its new text is no shift of the old one, and its value another. */
const lostAt = (at: CellAt, stored: string): RewrittenCell => ({ at, stored, grown: true, seed: true, placed: false });

/**
 * One formula through a tab change: a splice for a rename, broken references for a delete, or the problem. `shared`: the
 * cells that go by another's text, by their group; `lost`: the groups whose text lost what it named, and that text.
 */
function tabCell(
  p: Omit<SheetPass, "c">,
  cell: CellEl,
  c: TabChange,
  tables: (name: string) => SheetKey | null,
  shared: Map<string, CellAt[]>,
  lost: Map<string, string>,
): string | null {
  const f = cell.f;
  const body =
    f === undefined || attrAt(p.t, f, "t")?.value === "dataTable" ? null : textOf(p.t, f);
  const at: CellAt = { sheet: p.sheet.key, row: cell.row, col: cell.col };
  const group = f === undefined || attrAt(p.t, f, "t")?.value !== "shared" ? undefined : attrAt(p.t, f, "si")?.value;
  if (group !== undefined && (body === null || body.text === "")) shared.set(group, [...(shared.get(group) ?? []), at]);
  if (body === null || body.text === "") return null;
  if (c.kind === "rename_columns" && c.keep.has(`${String(at.sheet)}!${at.row},${at.col}`)) return null;
  const where = addressAt(p.book.model, at);
  const r = tabFormula(body.text, siteOf(p.book.model, p.sheet.key), c, tables);
  if (!r.ok) {
    if (r.why === "three_d_reference") return `three_d:${where}: =${shownFormula(body.text)}`;
    const own = c.kind === "rename" && p.sheet.key === c.sheet;
    return own || namesSheet(body.text, tabName(c))
      ? `unparsed:${where}`
      : null;
  }
  for (const ref of r.broken)
    p.out.broken.push({
      at: where,
      formula: `=${shownFormula(body.text)}`,
      reads: ref,
      label: labelOf(p.book.model, p.sheet, at),
    });
  if (!r.changed) return null;
  p.splices.push(textSplice(body, r.text));
  p.out.rewrites.push({ at: where, holder: "cells", now: `=${shownFormula(r.text)}`, where: null });
  // One that lost what it named is worked out again, and those that share its text with it.
  if (breaks(c)) {
    p.out.cells.push(lostAt(at, r.text));
    if (group !== undefined) lost.set(group, r.text);
  }
  return null;
}

function tabCells(book: HolderBook, c: TabChange): HolderResult {
  const out = new EditsBuilder();
  const problems: string[] = [];
  const tables = tableSheets(book.model);
  for (const sheet of book.model.sheets) {
    if (sheet.kind !== "worksheet" || sheet.part === null) continue;
    if (c.kind === "delete_sheet" && sheet.key === c.sheet) continue;
    if (!holdsFormulas(sheet)) continue;
    const t = tokensOf(book.doc, sheet.part);
    const p = { book, sheet, t, edited: false, out, splices: [] as XmlSplice[] };
    const [shared, lost] = [new Map<string, CellAt[]>(), new Map<string, string>()];
    for (const row of rowsOf(t, sheetDataOf(t)))
      for (const cell of row.cells) {
        const problem = tabCell(p, cell, c, tables, shared, lost);
        if (problem !== null) problems.push(problem);
      }
    for (const [group, text] of lost) for (const at of shared.get(group) ?? []) out.cells.push(lostAt(at, text));
    out.spliceAll(sheet.part, p.splices);
  }
  return refusedFor(c, problems) ?? out.done();
}

function refusedFor(
  c: { readonly index: number },
  problems: readonly string[],
): HolderResult | null {
  const three = problems.filter((x) => x.startsWith("three_d:")).map((x) => x.slice(8));
  if (three.length > 0) return { refused: threeD(c, three) };
  const unparsed = problems.filter((x) => x.startsWith("unparsed:")).map((x) => x.slice(9));
  if (unparsed.length > 0) return { refused: formulaUnparsed(c, unparsed) };
  return null;
}

export const cellsHolder: ReferenceHolder = {
  kind: "cells",
  ops: ["shift", "rename", "rename_columns", "delete_sheet"],
  rewrite: (book: HolderBook, c: AnyChange): HolderResult =>
    "kind" in c ? tabCells(book, c) : rewriteCells(book, c),
};
