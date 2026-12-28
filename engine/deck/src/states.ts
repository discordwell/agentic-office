// What the colours of a table's cells say of their words: a column whose words each have one fill and one colour of
// their own, unlike another word's (Red, Amber and Green, each filled), colours its cells by their word. Each cell is
// read as the save leaves it, or as the base held it where the save deletes its row or changes its words and names no
// colour for it, so a state the save takes off every row that stays still shows its colour. The deck's other tables
// answer for a word this one lacks, where a column of theirs colours the same words alike or has the same heading.
import { isFigure, wordOf } from "@agentic-office/contracts/states";
import { allPieces, type PieceNode, type RowNode, type SlideDoc } from "@agentic-office/service/ao/deck";
import { entriesOf, numbered, rowsWere, type Entries } from "./table-entries.ts";

/** A cell's own fill and its words' own colour as its table's line names them; null for none. */
export interface Tint {
  readonly fill: string | null;
  readonly ink: string | null;
}

export interface Cell {
  readonly anchor: string;
  readonly word: string;
  readonly tint: Tint;
  /** Its row's first cell's words, which name the row. */
  readonly row: string;
  /** Whether it is read as the base held it: this save deletes its row, or changes its words. */
  readonly was: boolean;
  /** Its table where it is another's. */
  readonly of: { readonly table: string; readonly file: string } | null;
}

/** Another table's column that colours its cells by their word. */
export interface CodedColumn {
  readonly heading: string;
  /** Whether each of its table's rows is one colour across. */
  readonly wide: boolean;
  readonly cells: readonly Cell[];
}

/** A table's line and rows in the base and as the folder holds them now. */
export interface Sides {
  readonly piece: PieceNode;
  readonly now: PieceNode;
}

const keyOf = (t: Tint): string => `${t.fill ?? ""}|${t.ink ?? ""}`;
const tinted = (x: Cell): boolean => x.tint.fill !== null || x.tint.ink !== null;
const tints = (cells: readonly Cell[]): Set<string> => new Set(cells.map((x) => keyOf(x.tint)));
const words = (cells: readonly Cell[]): Set<string> => new Set(cells.map((x) => x.word));

/** A table's header row is its first, unless its line says none is marked. */
export const hasHeader = (p: PieceNode): boolean => !p.facts.includes("no header row marked");

const NONE: Entries = new Map();
const readable = (p: PieceNode, fact: string): Entries | null => {
  const e = entriesOf(p, fact);
  return "bad" in e ? null : e;
};

/** The entry that colours a cell: its own, or its row's, from 0. */
const entry = (e: Entries, anchor: string, row: number): string | null =>
  e.get(`{${anchor}}`) ?? e.get(`row ${row + 1}`) ?? null;

/** Whether a table's line names a fill or words' colour for the cell. */
export const names = (p: PieceNode, anchor: string): boolean =>
  ["cell fills ", "cell text "].some((f) => readable(p, f)?.has(`{${anchor}}`) === true);

/** Each cell anchor a table's lines hold now, with its words there. */
export const wordsNow = (rows: readonly RowNode[]): Map<string, string> =>
  new Map(rows.flatMap((r) => r.cells.flatMap((x) => (x.anchor === null ? [] : [[x.anchor, x.text] as const]))));

/**
 * The body rows' cells, each as the save leaves it or as the base held it (the head of this file). A fill or colour
 * the line does not name now is the one the cell had, as a save takes none away and writes none of a line whose
 * entries cannot be read whole (diff-cells.ts). Null when the base's entries cannot be, or a cell has no anchor.
 */
export function bodyOf({ piece: base, now }: Sides): Cell[][] | null {
  const facts = ["cell fills ", "cell text "] as const;
  const [fills, inks] = facts.map((f) => readable(base, f));
  if (fills == null || inks == null) return null;
  const [fillsNow, inksNow] = facts.map((f) => {
    const n = numbered({ base, now }, f);
    return "bad" in n ? NONE : n.is;
  });
  const were = rowsWere(base.rows, now.rows);
  const said = wordsNow(now.rows);
  const out: Cell[][] = [];
  for (const [i, r] of base.rows.entries()) {
    if (i === 0 && hasHeader(base)) continue;
    const name = r.cells[0];
    const row: Cell[] = [];
    for (const x of r.cells) {
      if (x.anchor === null) return null;
      const had = { fill: entry(fills, x.anchor, i), ink: entry(inks, x.anchor, i) };
      const has = {
        fill: entry(fillsNow ?? NONE, x.anchor, were.indexOf(i)) ?? had.fill,
        ink: entry(inksNow ?? NONE, x.anchor, were.indexOf(i)) ?? had.ink,
      };
      const text = said.get(x.anchor);
      const was = text === undefined || (wordOf(text) !== wordOf(x.text) && keyOf(has) === keyOf(had));
      row.push({
        anchor: x.anchor,
        word: wordOf(was ? x.text : text),
        tint: was ? had : has,
        row: (was ? undefined : said.get(name?.anchor ?? "")) ?? name?.text ?? "",
        was,
        of: null,
      });
    }
    out.push(row);
  }
  return out;
}

/** Whether every row is one colour across, so a row's colour is the row's, not a cell's. */
export const rowWide = (body: readonly (readonly Cell[])[]): boolean => body.every((r) => tints(r).size === 1);

/** A column's cells, less those the base held whose word a cell the save leaves has. */
export function columnOf(body: readonly (readonly Cell[])[], c: number): Cell[] {
  const col = body.flatMap((r) => r[c] ?? []);
  const live = words(col.filter((x) => !x.was));
  return col.filter((x) => !x.was || !live.has(x.word));
}

export const varied = (cells: readonly Cell[]): boolean => tints(cells).size > 1;

/** Whether each word of the cells has one colour. */
const single = (cells: readonly Cell[]): boolean => {
  const by = new Map<string, string>();
  return cells.every((x) => {
    const had = by.get(x.word);
    by.set(x.word, keyOf(x.tint));
    return had === undefined || had === keyOf(x.tint);
  });
};

/** Whether rows of these colours, in order, take two of them by turns. */
export function byTurns(rows: readonly (Tint | undefined)[]): boolean {
  const keys = rows.map((t) => (t === undefined ? "" : keyOf(t)));
  return keys.length > 2 && new Set(keys).size === 2 && keys.every((k, i) => i < 2 || k === keys[i - 2]);
}

/** What a column's own cells leave open: which column it is, and whether its table's rows are each one colour. */
interface Column {
  readonly at: number;
  readonly heading: string;
  /** Its header cell's own fill, as the table's line names it. */
  readonly headFill: string | null;
  readonly wide: boolean;
}

/**
 * Whether the cells' colours go with their words: each word has one, and they differ; or every cell has the one word
 * and the one colour, not a shade of the column, its rows or its figures. Rows filled by turns say no word's colour where
 * no two hold the same word.
 */
function coded(cells: readonly Cell[], col: Column): boolean {
  if (!single(cells) || !cells.some(tinted)) return false;
  if (varied(cells)) return !(col.wide && words(cells).size === cells.length && byTurns(cells.map((x) => x.tint)));
  const [word, ...more] = words(cells);
  return (
    more.length === 0 &&
    word !== undefined &&
    word !== "" &&
    !isFigure(word) &&
    col.at > 0 &&
    !col.wide &&
    col.headFill !== (cells[0]?.tint.fill ?? null)
  );
}

/** What a table says of its column `c`. */
function columnAt(p: PieceNode, c: number, wide: boolean): Column {
  const head = hasHeader(p) ? p.rows[0]?.cells[c] : undefined;
  const fills = readable(p, "cell fills ") ?? NONE;
  return {
    at: c,
    heading: wordOf(head?.text ?? ""),
    headFill: head?.anchor == null ? null : entry(fills, head.anchor, 0),
    wide,
  };
}

/** Whether another table's column speaks for this one's: no word coloured otherwise, and one alike or its heading. */
function agrees(own: readonly Cell[], col: Column, ownCoded: boolean, o: CodedColumn): boolean {
  if (o.wide !== col.wide || !single([...own, ...o.cells])) return false;
  const theirs = words(o.cells.filter(tinted));
  if (own.some((x) => tinted(x) && theirs.has(x.word))) return ownCoded || varied([...own, ...o.cells]);
  return ownCoded && col.heading !== "" && o.heading === col.heading;
}

/**
 * The cells that say which colour each word has in column `c` of the table, its own first, then other tables'; null
 * where its colours do not go with its words.
 */
export function statesOf(
  p: PieceNode,
  body: readonly (readonly Cell[])[],
  c: number,
  others: readonly CodedColumn[],
): Cell[] | null {
  const own = columnOf(body, c);
  if (!single(own) || !own.some(tinted)) return null;
  const col = columnAt(p, c, rowWide(body));
  const mine = coded(own, col);
  const theirs = others.filter((o) => o.cells[0]?.of?.table !== p.anchor && agrees(own, col, mine, o));
  return mine || theirs.length > 0 ? [...own, ...theirs.flatMap((o) => o.cells)] : null;
}

/** The columns of these slides' tables that colour their cells by their word, as the base holds them. */
export function codedColumns(docs: readonly { readonly file: string; readonly doc: SlideDoc }[]): CodedColumn[] {
  return docs.flatMap(({ file, doc }) =>
    allPieces(doc.pieces).flatMap((p) => {
      const body = p.rows.length === 0 || p.anchor === null ? null : bodyOf({ piece: p, now: p });
      if (body === null) return [];
      const [wide, of] = [rowWide(body), { table: p.anchor ?? "", file }];
      return [...(p.rows[0]?.cells.keys() ?? [])].flatMap((c): CodedColumn[] => {
        const col = columnAt(p, c, wide);
        const cells = columnOf(body, c);
        return coded(cells, col) ? [{ heading: col.heading, wide, cells: cells.map((x) => ({ ...x, of })) }] : [];
      });
    }),
  );
}
