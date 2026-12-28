// A table in the view: one block for the table, one per row a reader sees, and one per cell at the path between its
// row and its paragraphs, then the cell's own blocks. A row a pending change deletes is not shown, and no tool
// names it: its deletion, with the text it takes, and the changes its cells hold stay at its place, on the row
// shown next or after the last row shown, never under another row's cells. A table whose every row is deleted
// is not shown, and its rows' changes go to the next text block, as a paragraph deleted whole does. A cell keeps
// its place whatever its pending change. A row left out's cells' comments are listed by the first paragraph of the row
// that lists its deletion.
import type { Editability, Place, RevisionKind } from "@agentic-office/contracts";
import type { BlockKind, BlockPath } from "@agentic-office/types";
import { removes } from "../revisions/read/shape.ts";
import type { Revision, WBlock, WCell, WDoc, WPara, WRow, WTable } from "../wml/index.ts";
import type { LeftOutRow, ViewBody, ViewSource } from "./model.ts";
import { pendingOf, present, type Presented, type RawPending } from "./present.ts";

/** Where a paragraph inside a cell is: its table, row and first grid column, and what it inherits from its row. */
export interface CellContext {
  readonly table: number;
  readonly row: number;
  readonly column: number;
  readonly ordinal: number;
  readonly place: Place;
  readonly merged: boolean;
  readonly style: string;
}

/** What the flattener lends a table: its counters, its block list and its carried changes. */
export interface TableHost {
  readonly wdoc: WDoc;
  nextOrdinal(cell: CellContext | null): number;
  placeOf(ordinal: number): Place;
  structural(why: "structural"): Editability;
  add(
    path: BlockPath,
    kind: BlockKind,
    ordinal: number,
    place: Place,
    body: ViewBody,
    source: ViewSource,
    editable: Editability,
  ): number;
  setBody(at: number, body: ViewBody): void;
  carry(pending: readonly RawPending[]): void;
  /** Lists what is carried on the last text block shown after block `since`, if there is one. */
  settleCarry(since: number): void;
  /** Counts the list items of a row a pending change deletes, which Word counts until it is decided. */
  countGone(blocks: readonly WBlock[]): void;
  /** Paragraphs deleted whole: the next text block lists their comments and names them (ViewText.gone). */
  carryGone(paras: readonly WPara[]): void;
  /** Paragraphs deleted whole that text block `at` lists, with their comments. */
  giveGone(at: number, paras: readonly WPara[]): void;
  /** The blocks of a container; the view indexes of its direct blocks. */
  container(blocks: readonly WBlock[], prefix: BlockPath, cell: CellContext | null): number[];
}

interface TableAt {
  readonly t: WTable;
  readonly at: number;
  readonly path: BlockPath;
  readonly cell: CellContext | null;
  readonly style: string;
}

/** A table row a pending change deletes: the accepted view has no such row. */
export function rowDeleted(row: WRow): boolean {
  return row.mark !== null && removes([row.mark]);
}

/** A paragraph's text as one reading takes it. */
type Reading = (pres: Presented) => string;
const shownText: Reading = (pres) => pres.text;
/** The words a paragraph's pending deletions remove, or what it shows when none does: what a deleted row takes. */
const takenText: Reading = (pres) => {
  const gone = pres.pending.filter((p) => p.kind === "deletion").map((p) => p.text);
  return gone.length === 0 ? pres.text : gone.join("");
};

/** Each paragraph's text under blocks, as `read` takes it; the pending changes they hold go into `held`. */
function shownTexts(
  blocks: readonly WBlock[],
  wdoc: WDoc,
  held: RawPending[],
  read: Reading,
): string[] {
  return blocks.flatMap((b) => {
    if (b.k === "sdt") return shownTexts(b.blocks, wdoc, held, read);
    if (b.k === "tbl")
      return b.rows.flatMap((r) => r.cells.flatMap((c) => shownTexts(c.blocks, wdoc, held, read)));
    const pres = present(b.pieces, wdoc);
    held.push(...pres.pending);
    const text = read(pres);
    return text === "" ? [] : [text];
  });
}

export function cellText(c: WCell, wdoc: WDoc, held: RawPending[] = []): string {
  return shownTexts(c.blocks, wdoc, held, shownText).join(" ");
}

export function rowText(row: WRow, wdoc: WDoc, held: RawPending[] = []): string {
  return row.cells.map((c) => cellText(c, wdoc, held)).join(" | ");
}

const ROW_KIND: Readonly<Record<Revision["kind"], RevisionKind>> = {
  ins: "row_insertion",
  del: "row_deletion",
  moveFrom: "row_deletion",
  moveTo: "row_insertion",
  format: "row_format",
};
const CELL_KIND: Readonly<Record<Revision["kind"], RevisionKind>> = {
  ins: "cell_insertion",
  del: "cell_deletion",
  moveFrom: "cell_deletion",
  moveTo: "cell_insertion",
  format: "cell_merge",
};

/** A row's or a cell's own mark as the grid lists it, by the registry's kind. */
const structureChange = (
  mark: Revision,
  kinds: Readonly<Record<Revision["kind"], RevisionKind>>,
  text: string,
): RawPending => ({ ...pendingOf(mark, text), kind: kinds[mark.kind] });

/** The marks of the paragraphs under blocks, a nested table's included. */
const marksIn = (blocks: readonly WBlock[]): Revision[] =>
  blocks.flatMap((b) =>
    b.k === "sdt"
      ? marksIn(b.blocks)
      : b.k === "tbl"
        ? b.rows.flatMap((r) => r.cells.flatMap((c) => marksIn(c.blocks)))
        : b.mark === null
          ? []
          : [b.mark],
  );

/**
 * A row deletion with `parts`, and its row's paragraph marks its author deleted: no line lists a mark under a deleted
 * row, which goes with the row's deletion, as Word and the core write one, so Reject of it gives them back too.
 */
function rowDeletion(row: WRow, deletion: RawPending, parts: readonly RawPending[]): RawPending {
  const marks = row.cells
    .flatMap((c) => marksIn(c.blocks))
    .filter((m) => m.kind === "del" && (m.author ?? "") === deletion.author)
    .map((m) => pendingOf(m, ""));
  const keys = [...parts, ...marks].map((p) => p.key);
  return keys.length === 0 ? deletion : { ...deletion, parts: keys };
}

/**
 * A row a pending change deletes, as its place lists it: the deletion names the text the row takes, cell by cell. Its
 * author's deletions of the row's words are part of it; the holds are the rest.
 */
function leftOut(wdoc: WDoc, row: WRow, mark: Revision): LeftOutRow {
  const held: RawPending[] = [];
  const text = row.cells
    .map((c) => shownTexts(c.blocks, wdoc, held, takenText).join(" "))
    .join(" | ");
  const author = mark.author ?? "";
  const own = (p: RawPending): boolean => p.kind === "deletion" && p.author === author;
  return {
    deletion: rowDeletion(row, structureChange(mark, ROW_KIND, text), held.filter(own)),
    holds: held.filter((p) => !own(p)),
  };
}

/** A row of a table whose every row a pending change deletes: its deletion and its changes go to the next text block. */
function carryRow(h: TableHost, row: WRow): void {
  if (row.mark === null) return;
  const held: RawPending[] = [];
  h.carry([rowDeletion(row, pendingOf(row.mark, rowText(row, h.wdoc, held)), []), ...held]);
  h.carryGone(cellParas([row]));
  for (const c of row.cells) h.countGone(c.blocks);
}

/** The paragraphs of rows' cells, those of a table or a control in a cell too, which go with the row. */
const cellParas = (rows: readonly WRow[]): WPara[] => {
  const of = (blocks: readonly WBlock[]): WPara[] => blocks.flatMap((b) => (b.k === "p" ? [b] : b.k === "sdt" ? of(b.blocks) : cellParas(b.rows)));
  return rows.flatMap((r) => r.cells.flatMap((c) => of(c.blocks)));
};

/** For each grid column, the view index of the cell above that a vertical merge there would continue. */
type Above = Map<number, number>;

function cell(
  h: TableHost,
  c: WCell,
  k: number,
  row: {
    readonly w: WRow;
    readonly at: number;
    readonly path: BlockPath;
    readonly r: number;
    readonly ordinal: number;
    readonly place: Place;
  },
  of: TableAt,
  above: { readonly was: Above; readonly now: Above; column: number },
): { readonly view: number; readonly blocks: number[] } {
  // A cell, and every block in it, shares its row's ordinal and place.
  const { ordinal, place } = row;
  const column = above.column;
  // A struck cell has no column left: the table's grid went on without it, and it goes on a struck one above it alone.
  const isStruck = c.mark?.kind === "del";
  const down = isStruck ? column - 0.5 : column;
  const continues = c.vmerge === "continue" ? (above.was.get(down) ?? null) : null;
  const pending = c.mark === null ? null : structureChange(c.mark, CELL_KIND, cellText(c, h.wdoc));
  const body: ViewBody = {
    k: "cell",
    table: of.at,
    row: row.at,
    column,
    span: c.span,
    continues,
    pending,
  };
  const source: ViewSource = { k: "row", cell: c, row: row.w, table: of.t };
  const path = [...row.path, k];
  const view = h.add(path, "cell", ordinal, place, body, source, h.structural("structural"));
  if (c.vmerge !== null) above.now.set(down, view);
  if (c.mark !== null && c.mark.kind !== "format")
    h.carry([pendingOf(c.mark, cellText(c, h.wdoc))]);
  const context: CellContext = {
    table: of.at,
    row: row.r + 1,
    column,
    ordinal,
    place,
    merged: c.span > 1 || c.vmerge !== null,
    style: of.style,
  };
  if (!isStruck) above.column += c.span;
  return { view, blocks: h.container(c.blocks, path, context) };
}

type RowBody = Extract<ViewBody, { k: "row" }>;

function row(
  h: TableHost,
  w: WRow,
  r: number,
  of: TableAt,
  was: Above,
  before: readonly LeftOutRow[],
): { readonly at: number; readonly now: Above; readonly body: RowBody } {
  const ordinal = h.nextOrdinal(of.cell);
  const place = of.cell?.place ?? h.placeOf(ordinal);
  const path = [...of.path, r];
  const own = w.mark === null ? [] : [structureChange(w.mark, ROW_KIND, rowText(w, h.wdoc))];
  const empty: RowBody = {
    k: "row",
    table: of.at,
    cells: [],
    grid: [],
    header: w.header,
    pending: own,
    deletedBefore: before,
    deletedAfter: [],
  };
  const source: ViewSource = { k: "row", row: w, table: of.t };
  const at = h.add(path, "row", ordinal, place, empty, source, h.structural("structural"));
  if (w.mark !== null) h.carry([pendingOf(w.mark, rowText(w, h.wdoc))]);
  const above = { was, now: new Map<number, number>(), column: 1 };
  const cells = w.cells.map((c, k) => cell(h, c, k, { w, at, path, r, ordinal, place }, of, above));
  // What the last cells hold, struck, is this row's, and not the next one's.
  if (w.cells.at(-1)?.mark?.kind === "del") h.settleCarry(at);
  const body: RowBody = {
    ...empty,
    cells: cells.map((c) => c.blocks),
    grid: cells.map((c) => c.view),
  };
  h.setBody(at, body);
  return { at, now: above.now, body };
}

/**
 * The view blocks of a table; returns the table's own index, or none when every row is deleted, as Word records a
 * deleted table: its rows' changes are then carried.
 */
export function viewTable(
  h: TableHost,
  t: WTable,
  path: BlockPath,
  cell: CellContext | null,
  style: string,
): number[] {
  const rows = t.rows.filter((w) => !rowDeleted(w));
  if (rows.length === 0 && t.rows.length > 0) {
    for (const w of t.rows) carryRow(h, w);
    return [];
  }
  const ordinal = h.nextOrdinal(cell);
  const place = cell?.place ?? h.placeOf(ordinal);
  const merged = rows.some((w) => w.cells.some((c) => c.span > 1 || c.vmerge !== null));
  const columns = Math.max(0, ...rows.map((w) => w.cells.reduce((sum, c) => (c.mark?.kind === "del" ? sum : sum + c.span), 0)));
  const body: ViewBody = {
    k: "table",
    rows: rows.length,
    columns,
    headerRow: rows[0]?.header ?? false,
    merged,
    style,
  };
  const at = h.add(
    path,
    "table",
    ordinal,
    place,
    body,
    { k: "tbl", table: t },
    h.structural("structural"),
  );
  const of: TableAt = { t, at, path, cell, style };
  let shown = 0;
  let above: Above = new Map();
  let dropped: LeftOutRow[] = [];
  let droppedRows: WRow[] = [];
  let last: { readonly at: number; readonly body: RowBody } | null = null;
  for (const w of t.rows) {
    if (w.mark !== null && rowDeleted(w)) {
      dropped.push(leftOut(h.wdoc, w, w.mark));
      droppedRows.push(w);
      for (const c of w.cells) h.countGone(c.blocks);
      continue;
    }
    // The rows left out before this one: its first cell's first paragraph lists their comments.
    h.carryGone(cellParas(droppedRows));
    const r = row(h, w, shown++, of, above, dropped);
    above = r.now;
    dropped = [];
    droppedRows = [];
    last = r;
  }
  if (last !== null && dropped.length > 0) {
    h.setBody(last.at, { ...last.body, deletedAfter: dropped });
    const first = last.body.cells[0]?.[0];
    if (first !== undefined) h.giveGone(first, cellParas(droppedRows));
  }
  return [at];
}
