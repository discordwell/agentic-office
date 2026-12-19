// The look a new table row takes, as the fills its table line names for the rows there say, each row's words and
// fills as the same save leaves them, since its look is copied once they are written. Where a column's own
// fills differ from row to row and each of its words has one fill (states coloured by their word), a new cell takes
// the look of a cell holding its word, or with none the plain look, no fill of its own, which the table's style fills.
// Where each row's cells share one fill, the whole row follows such a column: the one with the fewest words, the last
// of equals. Any other cell copies the cell of the row it is put beside. The receipt says what fill each new cell of a
// column whose fills differ took, so the agent can change it. A row moved here from another table keeps its cells'
// looks.
import type { CellNode, PieceNode, RowNode } from "@agentic-office/service/ao/deck";
import { q } from "./change.ts";
import { entriesOf } from "./diff-cells.ts";

interface Cell {
  readonly anchor: string;
  readonly word: string;
  /** Its own fill as its table line names it; null for none. */
  readonly fill: string | null;
  /** Its row's first cell's words, which name the row. */
  readonly row: string;
}

export interface RowLook {
  /** Per new cell, the base cell whose look it takes, or null for the plain look; absent: each the cell beside's. */
  readonly like?: readonly (string | null)[];
  /** What the receipt adds to the row's line: the fills it took, or "". */
  readonly said: string;
}

const wordOf = (text: string): string => text.replace(/\*+/gu, "").trim().toLowerCase();
const fillName = (fill: string | null): string => (fill === null ? "with no fill of its own" : `filled ${fill}`);

/** A table's line and rows in the base and as the folder holds them now. */
interface Sides {
  readonly piece: PieceNode;
  readonly now: PieceNode;
}

/**
 * The cells of the body rows that stay (`stay`, their anchors), column by column, with their words and own fills after
 * the save: a fill its line names now, by cell or by row (its row in the base), else the one it had, as a save takes
 * none away and writes none of a line whose fills cannot be read whole (diff-cells.ts); null when the base's cannot.
 */
function columnsOf({ piece: base, now }: Sides, stay: ReadonlySet<string>): Cell[][] | null {
  const was = entriesOf(base, "cell fills ");
  const read = entriesOf(now, "cell fills ");
  if ("bad" in was) return null;
  const is = "bad" in read ? new Map<string, string>() : read;
  const words = new Map(now.rows.flatMap((r) => r.cells.map((x) => [x.anchor ?? "", x.text] as const)));
  const header = !base.facts.includes("no header row marked");
  const columns: Cell[][] = [];
  base.rows.forEach((r, i) => {
    if (header && i === 0) return;
    const name = (x: CellNode | undefined): string => words.get(x?.anchor ?? "") ?? x?.text ?? "";
    r.cells.forEach((x, c) => {
      if (x.anchor === null || !stay.has(x.anchor)) return;
      const keys = [`{${x.anchor}}`, `row ${i + 1}`];
      const fill = [is, was].flatMap((e) => keys.flatMap((k) => e.get(k) ?? []))[0] ?? null;
      (columns[c] ??= []).push({ anchor: x.anchor, word: wordOf(name(x)), fill, row: name(r.cells[0]) });
    });
  });
  return columns;
}

const varied = (cells: readonly Cell[]): boolean => new Set(cells.map((x) => x.fill)).size > 1;

/** Whether each word of the column has one fill, and the fills differ. */
function keyed(cells: readonly Cell[]): boolean {
  const fills = new Map<string, string | null>();
  for (const x of cells) {
    if (fills.has(x.word) && fills.get(x.word) !== x.fill) return false;
    fills.set(x.word, x.fill);
  }
  return varied(cells);
}

/** Whether every row's cells share one fill: the fills are the rows'. */
function rowWide(columns: readonly Cell[][]): boolean {
  const rows = columns[0]?.length ?? 0;
  return [...Array(rows).keys()].every((i) => new Set(columns.map((c) => c[i]?.fill)).size === 1);
}

/** The column whose words the rows' fills follow: of the keyed ones, the fewest words, the last of equals. */
function keyColumn(columns: readonly Cell[][]): number | null {
  let best: number | null = null;
  columns.forEach((cells, c) => {
    if (!keyed(cells)) return;
    const n = new Set(cells.map((x) => x.word)).size;
    const had = best === null ? Infinity : new Set(columns[best]?.map((x) => x.word)).size;
    if (n <= had) best = c;
  });
  return best;
}

interface Looks {
  readonly like: (string | null)[];
  readonly said: string[];
}

/** Each new cell's look, by its column, and what the receipt says of it. */
function byColumn(columns: readonly Cell[][], beside: RowNode, cells: readonly string[], where: string): Looks {
  const out: Looks = { like: [], said: [] };
  cells.forEach((text, c) => {
    const col = columns[c] ?? [];
    const near = beside.cells[c]?.anchor ?? null;
    const hit = keyed(col) ? col.find((x) => x.word === wordOf(text)) : undefined;
    out.like.push(keyed(col) ? (hit?.anchor ?? null) : near);
    if (!varied(col)) return;
    if (!keyed(col)) {
      const fill = col.find((x) => x.anchor === near)?.fill ?? null;
      out.said.push(`${q(text)} ${fillName(fill)}, as the row it is put ${where}`);
    } else if (hit === undefined)
      out.said.push(`${q(text)} with no fill of its own, the plain look: no row of this table holds it`);
    else out.said.push(`${q(text)} ${fillName(hit.fill)}, as in the row of ${q(hit.row)}`);
  });
  return out;
}

/** The whole row's look, after the row whose key column `k` holds its word, else the plain look. */
function byRow(columns: readonly Cell[][], base: PieceNode, k: number, cells: readonly string[]): Looks {
  const word = cells[k] ?? "";
  const unmarked = base.facts.includes("no header row marked");
  const named = unmarked ? `column ${k + 1}` : q(base.rows[0]?.cells[k]?.text ?? "");
  const hit = columns[k]?.find((x) => x.word === wordOf(word));
  if (hit === undefined)
    return {
      like: cells.map(() => null),
      said: [`with no fill of its own, the plain look: no row's ${named} is ${q(word)}`],
    };
  const i = columns[k]?.indexOf(hit) ?? -1;
  return {
    like: columns.map((col) => col[i]?.anchor ?? null),
    said: [`${fillName(hit.fill)}, as the row of ${q(hit.row)}, whose ${named} is ${q(word)} too`],
  };
}

/**
 * The row a new row put `where` beside `near` looks like by default, as deck.table's add_row takes it: `near`, but under
 * the header row the first body row, one that stays (`stay`) where any does.
 */
function lookRow(base: PieceNode, near: RowNode, where: string, stay: ReadonlySet<string>): RowNode {
  const head = base.rows[0]?.cells[0]?.anchor;
  if (where !== "after" || base.facts.includes("no header row marked") || near.cells[0]?.anchor !== head) return near;
  const body = base.rows.slice(1);
  return body.find((r) => r.cells.some((x) => x.anchor !== null && stay.has(x.anchor))) ?? body[0] ?? near;
}

/** Where a new row goes: `where` ("after" or "before") the row it is put beside; the rows with a cell in `stay` stay. */
interface Place {
  readonly where: string;
  readonly stay: ReadonlySet<string>;
}

/**
 * The look of a row moved here from another table, each of its cells `own` (an anchor of that table's, or null for
 * one typed with none, which takes the look of the cell beside).
 */
export function movedLook(base: PieceNode, near: RowNode, own: readonly (string | null)[], at: Place): RowLook {
  const beside = lookRow(base, near, at.where, at.stay);
  const typed = own.includes(null) ? `; its cells with no anchor as the row it is put ${at.where}` : "";
  return {
    like: own.map((a, c) => a ?? beside.cells[c]?.anchor ?? null),
    said: `each cell as it looked there${typed}`,
  };
}

/**
 * The look of a new row of `cells` put `where` ("after" or "before") the row `near` of the table `sides` holds, whose
 * rows with a cell in `stay` stay.
 */
export function rowLook(sides: Sides, near: RowNode, cells: readonly string[], at: Place): RowLook {
  const base = sides.piece;
  const beside = lookRow(base, near, at.where, at.stay);
  const columns = columnsOf(sides, at.stay);
  if (columns === null || columns.length !== cells.length || !columns.some(varied)) return { said: "" };
  const k = rowWide(columns) ? keyColumn(columns) : null;
  const looks = k === null ? byColumn(columns, beside, cells, at.where) : byRow(columns, base, k, cells);
  const said = looks.said.join("; ");
  const same = looks.like.every((a, c) => a !== null && a === near.cells[c]?.anchor);
  return same ? { said } : { like: looks.like, said };
}
