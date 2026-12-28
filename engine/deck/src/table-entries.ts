// The entries of a table's line that name its cells, `cell fills row 2 accent1, {a1b2c3} FFD966` and `cell text …`: a
// cell by its anchor, a row by its number, each cell no other entry names by a colour alone or after `all`. A row's
// number counts the rows as the lines under the line stand once the save is done, those it adds with the rest and those
// it deletes left out, so the base's entries are put in the same numbers to say which the line changes. A line whose
// entries stand as they were, those of rows gone aside, with none beside them but a new row's, asks for that one alone.
import { colourOf, type PieceNode, type RowNode } from "@agentic-office/service/ao/deck";

const ENTRY = /^(row \d+|\{[a-z0-9]+\}|all) (.+)$/u;
/** The entry of every cell no other one names. */
export const ALL = "all";

export type Entries = ReadonlyMap<string, string>;

/** A fact's entries by `row N` or `{anchor}`, or the first entry that names neither. */
export function entriesOf(p: PieceNode, fact: string): Map<string, string> | { readonly bad: string } {
  const out = new Map<string, string>();
  const text = p.facts.find((f) => f.startsWith(fact))?.slice(fact.length) ?? "";
  for (const e of text.split(", ").map((x) => x.trim())) {
    if (e === "") continue;
    const m = ENTRY.exec(e);
    if (m === null && (e === "none" || colourOf(e) !== null)) {
      out.set(ALL, e);
      continue;
    }
    if (m === null) return { bad: e };
    out.set(m[1] ?? "", (m[2] ?? "").trim());
  }
  return out;
}

/** Whether the entry of a cell or of its row, counted from 1, is among a line's. */
export const isNamed = (entries: { has(key: string): boolean }, row: number, cell: string | null): boolean =>
  entries.has(`row ${row}`) || (cell !== null && entries.has(cell));

/** The row an entry names, from 0; null for a cell's or that of them all. */
export function rowIn(entry: string): number | null {
  const n = /^row (\d+)$/u.exec(entry)?.[1];
  return n === undefined ? null : Number(n) - 1;
}

/** A table's line and rows in the base and as the folder holds them now. */
export interface TableSides {
  readonly base: PieceNode;
  readonly now: PieceNode;
}

/**
 * The base cell a kept row's cell with no anchor stands in for: the one at its column, in a row of the base's width,
 * that no line names now; null for any other.
 */
function ownCell(base: readonly RowNode[], row: RowNode, k: number, present: ReadonlySet<string>): string | null {
  const named = new Set(row.cells.flatMap((x) => (x.anchor === null ? [] : [x.anchor])));
  const was = base.find((b) => b.cells.some((x) => x.anchor !== null && named.has(x.anchor)));
  if (was === undefined || was.cells.length !== row.cells.length) return null;
  const own = was.cells[k]?.anchor ?? null;
  return own === null || present.has(own) ? null : own;
}

/** The rows now, a cell typed with no anchor in the place of its row's own cell under that one's; a new one's has none. */
export function rowsNow(base: readonly RowNode[], now: readonly RowNode[]): RowNode[] {
  const present = new Set(now.flatMap((r) => r.cells.flatMap((x) => (x.anchor === null ? [] : [x.anchor]))));
  return now.map((r) => ({ ...r, cells: r.cells.map((x, k) => ({ ...x, anchor: x.anchor ?? ownCell(base, r, k, present) })) }));
}

/** Whether a table's rows stand on their lines as the folder showed them. */
export const sameRows = (base: readonly RowNode[], now: readonly RowNode[]): boolean =>
  JSON.stringify(base.map((r) => r.cells)) === JSON.stringify(now.map((r) => r.cells));

/** The place among the base's rows of the row each line now is; null for one the save adds. */
export function rowsWere(base: readonly RowNode[], now: readonly RowNode[]): (number | null)[] {
  const at = new Map(base.flatMap((r, i) => r.cells.flatMap((x) => (x.anchor === null ? [] : [[x.anchor, i] as const]))));
  return now.map((r) => r.cells.map((x) => at.get(x.anchor ?? "")).find((i) => i !== undefined) ?? null);
}

/** A fact's entries in the base and now, both by the rows as they stand now. */
interface Numbered {
  readonly had: Entries;
  readonly is: Entries;
}

export function numbered({ base, now }: TableSides, fact: string): Numbered | { readonly bad: string } {
  const [was, is] = [entriesOf(base, fact), entriesOf(now, fact)];
  if ("bad" in is) return is;
  const were = rowsWere(base.rows, now.rows);
  const here = new Set(rowsNow(base.rows, now.rows).flatMap((r) => r.cells.map((x) => `{${x.anchor ?? ""}}`)));
  const old: Entries = "bad" in was ? new Map() : was;
  // Each entry of the base whose cells the table still has, and what it is called now.
  const stay = [...old].flatMap(([key, value]) => {
    const row = rowIn(key);
    if (row === null) return key === ALL || here.has(key) ? [{ key, value, to: key }] : [];
    const to = were.indexOf(row);
    return to < 0 ? [] : [{ key, value, to: `row ${to + 1}` }];
  });
  const had = new Map(stay.map((e) => [e.to, e.value] as const));
  const typed = [...is].filter(([key, value]) => old.get(key) !== value);
  const isNew = (key: string): boolean => {
    const row = rowIn(key);
    return row !== null && were[row] === null;
  };
  if (stay.every((e) => is.get(e.key) === e.value) && typed.every(([key]) => isNew(key))) return { had, is: new Map([...had, ...typed]) };
  // A cell's own entry left on the line though its row is gone went with it.
  return { had, is: new Map([...is].filter(([key, value]) => rowIn(key) !== null || key === ALL || here.has(key) || old.get(key) !== value)) };
}
