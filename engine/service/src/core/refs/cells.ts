// The cells holder: on the changed sheet every <row r> and <c r> at or past the line is renumbered and a deleted
// line's rows or cells are dropped, so the rows above keep their bytes; and every formula on every sheet goes through
// the formula shifter and rule 6. A shared follower holds no text: its master's moves, and expand.ts has already
// given its own formula to each member of a group the change would not keep whole. A sheet rename prints every
// formula that names the sheet with its new name; a sheet delete names every formula that reads the sheet as a broken
// reference.
import { quoteSheet, type CellAt, type SheetKey } from "@agentic-office/types";
import { FORMULA, HOLDS, HOLDS_BITS, rowOf, sheetXml, type CellRows, type Columns, type SheetModel } from "../sml/index.ts";
import { addressAt, labelOf } from "../sheet-ops/context.ts";
import { Carried, shownFormula, type FormulaSite } from "../formula/index.ts";
import type { XmlSplice, XmlTokens } from "../xml/index.ts";
import type { TextPiece } from "../xml/pieces.ts";
import { resized, shiftStored, siteOf, type FormulaShift } from "./formulas.ts";
import { PieceText } from "./piece-rows.ts";
import {
  attrAt,
  attrRemoval,
  attrSplice,
  cellText,
  removal,
  rowsFrom,
  textOf,
  textSplice,
  type CellEl,
  type RowEl,
} from "./sheet-xml.ts";
import { isUnreached } from "./unreached.ts";
import { inPlace, isDeleted, shiftLine, shiftSpan } from "./span.ts";
import { formulaUnparsed, threeD } from "./refusals.ts";
import { namesSheet, tableSheets, tabFormula, tabName } from "./parts/sheet-change.ts";
import {
  EditsBuilder,
  type AnyChange,
  type HolderBook,
  type HolderChange,
  type HolderResult,
  type ReferenceHolder,
  type Rewrite,
  type RewrittenCell,
  type TabChange,
} from "./types.ts";

interface SheetPass {
  readonly book: HolderBook;
  readonly sheet: SheetModel;
  readonly c: HolderChange;
  readonly edited: boolean;
  readonly out: EditsBuilder;
  readonly site: FormulaSite;
  readonly carried: Carried;
}
/** A piece gone through by its tokens. */
interface TokenPass extends SheetPass {
  readonly t: XmlTokens;
  readonly splices: XmlSplice[];
}

/** Functions whose value depends on the cell's own place or reads cells no static graph knows. */
const PLACED: ReadonlySet<string> = new Set(["ROW", "COLUMN", "CELL", "OFFSET", "INDIRECT"]);
const isPositional = (functions: readonly string[]): boolean => functions.some((f) => PLACED.has(f));

const isShared = (t: XmlTokens, el: number): boolean => attrAt(t, el, "t")?.value === "s";

/** A delete takes the element: count its shared string, and drop it. */
function drop(p: TokenPass, el: number, cells: readonly CellEl[]): void {
  p.splices.push(removal(p.t, el));
  p.out.strings += cells.filter((c) => isShared(p.t, c.el)).length;
}

/** The reference as the receipt prints it: with its sheet when the formula names none. */
const readsText = (p: SheetPass, ref: string): string =>
  ref.includes("!") ? ref : `${quoteSheet(p.sheet.name)}!${ref}`;

type Place = Pick<CellAt, "row" | "col">;
const isKept = (p: SheetPass, { row, col }: Place): boolean => p.c.keep?.has(`${String(p.sheet.key)}!${row},${col}`) === true;
const rewriteOf = (p: SheetPass, now: CellAt, text: string): Rewrite => ({ at: addressAt(p.book.model, now), holder: "cells", now: `=${shownFormula(text)}`, where: null });

/** A cell's formula through the change by its tokens: its new text, null where that is the old one, or a problem where the
 * shifter cannot read it or the change cuts a 3D span. `text`: as it is stored; "" for one its master holds. */
function formula(p: SheetPass, cell: Place, now: CellAt, text: string): string | null | { readonly problem: string } {
  const at: CellAt = { sheet: p.sheet.key, row: cell.row, col: cell.col };
  if (text === "") return follower(p, cell, now);
  if (isKept(p, cell)) return null;
  const r = shiftStored(text, p.site, p.c, cell.row);
  const where = (): string => addressAt(p.book.model, at);
  if (!r.ok) {
    const named = text.toLowerCase().includes(changedName(p).toLowerCase());
    if (r.why === "three_d_reference") return { problem: `three_d:${where()}: =${shownFormula(text)}` };
    return p.edited || named ? { problem: `unparsed:${where()}` } : null;
  }
  for (const ref of r.broken)
    p.out.broken.push({
      at: where(),
      formula: `=${shownFormula(text)}`,
      reads: readsText(p, ref),
      label: labelOf(p.book.model, p.sheet, at),
    });
  record(p, cell, now, text, r);
  return r.changed ? r.text : null;
}

/** A shared follower holds no text, so nothing is spliced: it follows its master's. A group expand.ts keeps shared
 * shifts alike in every member, so the follower is recorded as its own formula would be: a seed, or grown. */
function follower(p: SheetPass, cell: Place, now: CellAt): null {
  const f = p.sheet.cells.get(cell.row, cell.col)?.formula;
  if (f?.storage !== "shared_follower" || f.stored === "") return null;
  const r = shiftStored(f.stored, p.site, p.c, cell.row);
  if (r.ok) record(p, cell, now, f.stored, r);
  return null;
}

/** What the effect and recalculation take from a shifted formula. */
function record(p: SheetPass, cell: Place, now: CellAt, stored: string, r: Extract<FormulaShift, { ok: true }>): void {
  const moved = now.row !== cell.row || now.col !== cell.col;
  const placed = isPositional(p.sheet.cells.get(cell.row, cell.col)?.formula?.functions ?? []);
  if (!r.changed) {
    if (moved && placed) p.out.cells.push({ at: now, grown: false, seed: false, placed: true });
    return;
  }
  const seed = r.grown || resized(stored, r.text);
  if (seed || placed) p.out.cells.push({ at: now, grown: r.grown, seed, placed });
  if (r.grown)
    p.out.widened.push({
      at: addressAt(p.book.model, now),
      from: `=${shownFormula(r.plain)}`,
      to: `=${shownFormula(r.text)}`,
      cell: now,
    });
}

function changedName(p: SheetPass): string {
  return p.book.model.sheets.find((s) => s.key === p.c.sheet)?.name ?? "";
}

/** A row's spans "1:9" through a column change; removed when the change takes every column of it. */
function spans(p: TokenPass, row: RowEl): XmlSplice | null {
  const a = attrAt(p.t, row.el, "spans");
  const m = a === null ? null : /^(\d+):(\d+)$/u.exec(a.value);
  if (a === null || m === null) return null;
  const s = shiftSpan(Number(m[1]), Number(m[2]), { ...p.c, grow: null });
  if (s === null) return attrRemoval(p.t, row.el, "spans");
  const next = `${s[0]}:${s[1]}`;
  return next === a.value ? null : attrSplice(p.t, row.el, "spans", next);
}

/** One row: renumbered or dropped, its cells renumbered or dropped, each formula shifted. Problems found, if any. */
function rowPass(p: TokenPass, row: RowEl, problems: string[]): void {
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
    const f = cell.f;
    if (f === undefined || attrAt(p.t, f, "t")?.value === "dataTable") continue;
    const now = { sheet: p.sheet.key, row: r, col };
    const body = textOf(p.t, f);
    const next = formula(p, cell, now, body?.text ?? "");
    if (next === null || body === null) continue;
    if (typeof next !== "string") {
      problems.push(next.problem);
      continue;
    }
    p.splices.push(textSplice(body, next));
    p.out.rewrites.push(rewriteOf(p, now, next));
  }
}

/** The formulas of a piece through the change, each new text by its cell's place; those that only follow are told as they are asked for. */
function formulasThrough(p: SheetPass, part: CellRows, c: Columns, problems: string[]): { readonly count: number; readonly text: (n: number) => string | undefined } {
  const long = new Map<number, string>();
  /** The new text by the pattern of the formula's form; undefined where it goes the long way, or stays. */
  const short = (n: number, at: Place): string | undefined => {
    const [form, f] = [part.formAt?.(n), c.formulas.get(n)];
    return form === undefined || f === undefined || f.text === "" ? undefined : p.carried.through(form, at, f.text);
  };
  const rows = p.edited && p.c.axis === "row";
  let count = 0;
  for (const [n, f] of c.formulas) {
    const at = { row: rowOf(c, n), col: c.cols[n] ?? 0 };
    if (f.t === "dataTable" || (rows && isDeleted(p.c, at.row))) continue;
    const now: CellAt = { sheet: p.sheet.key, row: rows ? (shiftLine(at.row, p.c) ?? at.row) : at.row, col: at.col };
    const form = part.formAt?.(n);
    const isPlaced = form === undefined || isPositional(form.functions);
    if (f.text === "") {
      if (isPlaced || !p.carried.isCarried(form, at, () => part.cell?.(n).formula?.stored ?? "")) follower(p, at, now);
      continue;
    }
    if (isKept(p, at)) continue;
    const next = isPlaced ? undefined : short(n, at);
    if (next === f.text) continue;
    if (next === undefined) {
      const told = formula(p, at, now, f.text);
      if (told === null) continue;
      if (typeof told !== "string") {
        problems.push(told.problem);
        continue;
      }
      long.set(n, told);
    }
    count++;
  }
  return {
    count,
    text(n) {
      const at = { row: rowOf(c, n), col: c.cols[n] ?? 0 };
      const told = long.get(n) ?? (isKept(p, at) ? undefined : short(n, at));
      return told === c.formulas.get(n)?.text ? undefined : told;
    },
  };
}

/** A piece through a change of rows, by the places its columns know; null where nothing of it changes. */
function byColumns(p: SheetPass, part: CellRows, c: Columns, piece: TextPiece, problems: string[]): (() => readonly XmlSplice[]) | null {
  const rows = p.edited && p.c.axis === "row";
  const line = (row: number): number => (rows ? (shiftLine(row, p.c) ?? row) : row);
  const { count, text } = formulasThrough(p, part, c, problems);
  p.out.rewrites.later(count, () =>
    [...c.formulas.keys()].flatMap((n) => {
      const next = rows && isDeleted(p.c, rowOf(c, n)) ? undefined : text(n);
      return next === undefined ? [] : [rewriteOf(p, { sheet: p.sheet.key, row: line(rowOf(c, n)), col: c.cols[n] ?? 0 }, next)];
    }),
  );
  if (rows && p.c.delta < 0 && c.bottom >= p.c.at) p.out.strings += sharedIn(p, c, piece);
  const moves = rows && c.bottom >= p.c.at && !inPlace(p.c);
  if (!moves && count === 0) return null;
  return () => {
    const at = new PieceText(piece.text, c);
    const splices: XmlSplice[] = [];
    const formulaAt = (n: number): void => {
      const next = text(n);
      if (next !== undefined) splices.push(textSplice(at.formula(n), next));
    };
    if (!moves) {
      for (const n of c.formulas.keys()) formulaAt(n);
      return splices;
    }
    for (const row of at.rows()) {
      if (isDeleted(p.c, row.row)) {
        splices.push({ from: row.from, to: row.to, text: "" });
        continue;
      }
      const r = line(row.row);
      if (r !== row.row) splices.push({ from: row.number.from, to: row.number.to, text: String(r) });
      for (let n = row.first; n < row.end; n++) {
        if (r !== row.row) {
          const own = at.address(n);
          splices.push({ from: own.from, to: own.to, text: cellText(r, c.cols[n] ?? 0) });
        }
        if (((c.kinds[n] ?? 0) & FORMULA) !== 0) formulaAt(n);
      }
    }
    return splices;
  };
}

/** The cells with a shared string in the rows of a piece that a delete takes. */
function sharedIn(p: SheetPass, c: Columns, piece: TextPiece): number {
  const at = new PieceText(piece.text, c);
  let count = 0;
  for (let k = 0; k < c.rows.length; k++) {
    if (!isDeleted(p.c, c.rows[k] ?? 0)) continue;
    for (let n = c.first[k] ?? 0; n < (c.first[k + 1] ?? 0); n++) {
      const holds = (c.kinds[n] ?? 0) & HOLDS_BITS;
      if (holds === HOLDS.shared || (holds === HOLDS.nothing && at.said(n, "t") === "s")) count++;
    }
  }
  return count;
}

function rewriteCells(book: HolderBook, c: HolderChange): HolderResult {
  const out = new EditsBuilder();
  const problems: string[] = [];
  for (const sheet of book.model.sheets) {
    if (sheet.kind !== "worksheet" || sheet.part === null) continue;
    const edited = sheet.key === c.sheet;
    const isReached = (x: CellRows): boolean => !isUnreached(x, sheet.key, [c]);
    if (!sheet.cells.parts.some(isReached)) continue;
    const { part, xml, pieced } = sheetXml(book.doc, sheet);
    const site = siteOf(book.model, sheet.key);
    const p: SheetPass = { book, sheet, c, edited, out, site, carried: new Carried(site, c) };
    for (const [k, piece] of pieced.pieces.entries()) {
      const own = sheet.cells.parts[k];
      if (own === undefined || !isReached(own)) continue;
      if (own.columns?.isInOrder === true && (c.axis === "row" || !edited)) {
        const splices = byColumns(p, own, own.columns, piece, problems);
        if (splices !== null) out.pieces.push({ part, piece: k, splices });
        continue;
      }
      const t = xml.pieceTokens(piece);
      const by: TokenPass = { ...p, t, splices: [] };
      for (const row of rowsFrom(t, 0, t.count)) rowPass(by, row, problems);
      if (by.splices.length > 0) out.pieces.push({ part, piece: k, splices: () => by.splices });
    }
  }
  return refusedFor(c, problems) ?? out.done();
}

const holdsFormulas = (p: CellRows): boolean => (p.columns === undefined ? p.rowNumbers().some((r) => p.row(r).some((x) => x.formula !== null)) : p.columns.formulas.size > 0);

/** Whether a tab change leaves #REF! where a formula names what goes. */
const breaks = (c: TabChange): boolean => (c.kind === "delete_sheet" ? c.breaks === true : c.kind === "rename_columns" && c.gone !== undefined);
/** A formula cell that lost what it named: its new text is no shift of the old one, and its value another. */
const lostAt = (at: CellAt): RewrittenCell => ({ at, grown: true, seed: true, placed: false });

/**
 * One formula through a tab change: a splice for a rename, broken references for a delete, or the problem. `shared`: the
 * cells that go by another's text, by their group; `lost`: the groups whose text lost what it named.
 */
function tabCell(
  p: Omit<TokenPass, "c" | "carried">,
  cell: CellEl,
  c: TabChange,
  tables: (name: string) => SheetKey | null,
  shared: Map<string, CellAt[]>,
  lost: Set<string>,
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
  const r = tabFormula(body.text, p.site, c, tables);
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
    p.out.cells.push(lostAt(at));
    if (group !== undefined) lost.add(group);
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
    if (!sheet.cells.parts.some(holdsFormulas)) continue;
    const { part, xml, pieced } = sheetXml(book.doc, sheet);
    const site = siteOf(book.model, sheet.key);
    const [shared, lost] = [new Map<string, CellAt[]>(), new Set<string>()];
    for (const [k, piece] of pieced.pieces.entries()) {
      const own = sheet.cells.parts[k];
      if (own === undefined || !holdsFormulas(own)) continue;
      const t = xml.pieceTokens(piece);
      const p = { book, sheet, t, edited: false, out, site, splices: [] as XmlSplice[] };
      for (const row of rowsFrom(t, 0, t.count))
        for (const cell of row.cells) {
          const problem = tabCell(p, cell, c, tables, shared, lost);
          if (problem !== null) problems.push(problem);
        }
      if (p.splices.length > 0) out.pieces.push({ part, piece: k, splices: () => p.splices });
    }
    for (const group of lost) for (const at of shared.get(group) ?? []) out.cells.push(lostAt(at));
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
