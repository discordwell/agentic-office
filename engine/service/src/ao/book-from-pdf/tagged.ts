// The tables a tagged PDF names itself: its structure tree (core/pdf/read/tagged.ts) holds each table's rows and each
// row's cells, with how many rows and columns a cell takes, and every character's marked content says which cell it is
// of. No place on the page is asked, so cells set close together, a merged head and a cell that wraps are as the file
// has them. A head row repeated on each page is one row there, its words drawn again: the first drawing is kept.
import type { PdfModel, TextLine } from "../../core/pdf/read/index.ts";
import type { EngineChar } from "../../core/pdf/read/lines.ts";
import type { StructTree } from "../../core/pdf/read/tagged.ts";
import { charXs } from "../word-from-pdf/text.ts";
import { isTable, type PrintedWord, type RawTable } from "./raw.ts";
import { placedCells, type Slot } from "./slots.ts";

/** Each character of a line's text by the structure element that holds it; null for a space, or one no element holds. */
function elementsOf(line: TextLine, chars: readonly EngineChar[], held: ReadonlyMap<number, number>): (number | null)[] {
  const out: (number | null)[] = Array.from({ length: line.text.length }, () => null);
  let i = 0;
  for (const span of line.spans) {
    const own = chars.slice(span.chars.first, span.chars.first + span.chars.count);
    for (let k = 0; k < span.text.length; k++) {
      const ch = span.text[k] ?? "";
      while (i < line.text.length && line.text[i] !== ch && /\s/u.test(line.text[i] ?? "")) i++;
      if (line.text[i] !== ch) continue;
      const c = own.find((o) => o.rect.x0 === span.xs[2 * k] && o.rect.x1 === span.xs[2 * k + 1] && o.ch.trim() !== "");
      out[i] = c === undefined || c.mcid < 0 ? null : (held.get(c.mcid) ?? null);
      i++;
    }
  }
  return out;
}

interface Tree {
  readonly tree: StructTree;
  /** The nearest element of one of these types over an element, itself included; -1 for none. */
  readonly over: (element: number, types: ReadonlySet<string>) => number;
}

function climbing(tree: StructTree): Tree {
  return {
    tree,
    over: (element, types) => {
      for (let e = element, hops = 0; e >= 0 && hops < 256; hops++) {
        const el = tree.elements[e];
        if (el === undefined) break;
        if (types.has(el.type)) return e;
        e = el.parent;
      }
      return -1;
    },
  };
}

const CELL = new Set(["TD", "TH"]);
const ROW = new Set(["TR"]);
const TABLE = new Set(["Table"]);
const CAPTION = new Set(["Caption"]);
const HEAD = new Set(["THead", "TBody", "TFoot", "Table"]);

/** A table's rows, each its cells in order, a cell of no words as well where the file names one. */
function rowsIn(t: Tree, table: number): Slot[][] {
  const { elements } = t.tree;
  const rows = new Map<number, Slot[]>(elements.flatMap((el, e) => (el.type === "TR" && t.over(el.parent, TABLE) === table ? [[e, []]] : [])));
  elements.forEach((el, element) => {
    if (!CELL.has(el.type)) return;
    const row = t.over(el.parent, ROW);
    const heads = el.type === "TH" || elements[t.over(elements[row]?.parent ?? -1, HEAD)]?.type === "THead";
    rows.get(row)?.push({ element, heads, ...(el.spans ?? { cols: 1, rows: 1 }) });
  });
  return [...rows.values()];
}

/** A line's words, one that runs from one cell into the next parted between them, each with its element. */
function wordsBy(line: TextLine, page: number, held: readonly (number | null)[], cellOf: (e: number) => number): { word: PrintedWord; element: number | null }[] {
  const xs = charXs(line);
  const size = line.spans[0]?.size ?? 10;
  return [...line.text.matchAll(/\S+/gu)].flatMap((m) => {
    const out: { word: PrintedWord; element: number | null }[] = [];
    let from = m.index;
    const end = m.index + m[0].length;
    const cell = (k: number): number => cellOf(held[k] ?? -1);
    for (let k = from + 1; k <= end; k++) {
      if (k < end && cell(k) === cell(from)) continue;
      const drawn = xs.slice(from, k).filter((x): x is readonly [number, number] => x !== null);
      const [x0, x1] = [Math.min(...drawn.map((x) => x[0]), Infinity), Math.max(...drawn.map((x) => x[1]), -Infinity)];
      out.push({ word: { line, from, to: k, size, page, x0: Math.min(x0, line.rect.x1), x1: Math.max(x1, line.rect.x0) }, element: held[from] ?? null });
      from = k;
    }
    return out;
  });
}

const wordText = (w: PrintedWord): string => w.line.text.slice(w.from, w.to);

/** A table of the file's own tags, the rows and columns no word stands in among its cells. */
export interface TaggedTable extends RawTable {
  /** The lines its caption's words are on. */
  readonly captioned: ReadonlySet<TextLine>;
  /** Its heading rows' words drawn again on its later pages under the same tags; its cells hold the first drawing. */
  readonly again: readonly PrintedWord[];
}

/** A head cell's words without those its table draws again on its later pages. */
function drawnOnce(words: readonly PrintedWord[]): PrintedWord[] {
  const pages = [...new Set(words.map((w) => w.page))];
  const on = (page: number | undefined): string => words.filter((w) => w.page === page).map(wordText).join(" ");
  return pages.length > 1 && pages.every((p) => on(p) === on(pages[0])) ? words.filter((w) => w.page === pages[0]) : [...words];
}

/**
 * The tables the file's tags name, with the lines each is read from. A table that holds another is a page's layout and
 * no table, and one with a word on its lines that no cell holds, as a form's value is, is left for the page to say.
 */
export function taggedTables(model: PdfModel, tree: StructTree | null, chars: readonly (readonly EngineChar[])[]): TaggedTable[] {
  if (tree === null) return [];
  const t = climbing(tree);
  const nested = new Set(tree.elements.flatMap((el) => (el.type === "Table" ? [t.over(el.parent, TABLE)] : [])));
  const inCell = new Map<number, PrintedWord[]>();
  const captions = new Map<number, PrintedWord[]>();
  const lines = new Map<number, Set<TextLine>>();
  const strays = new Set<TextLine>();
  model.pages.forEach((p, k) => {
    const held = tree.byPage.get(p.ref) ?? new Map<number, number>();
    for (const line of p.lines) {
      const by = elementsOf(line, chars[k] ?? [], held);
      for (const { word, element } of wordsBy(line, k + 1, by, (e) => t.over(e, CELL))) {
        const table = element === null ? -1 : t.over(element, TABLE);
        if (table < 0) strays.add(line);
        else lines.set(table, (lines.get(table) ?? new Set<TextLine>()).add(line));
        const cell = element === null ? -1 : t.over(element, CELL);
        if (cell >= 0) inCell.set(cell, [...(inCell.get(cell) ?? []), word]);
        else if (element !== null && table >= 0 && t.over(element, CAPTION) >= 0) captions.set(table, [...(captions.get(table) ?? []), word]);
      }
    }
  });
  return [...lines].flatMap(([table, of]): TaggedTable[] => {
    if (nested.has(table) || [...of].some((l) => strays.has(l))) return [];
    const rows = rowsIn(t, table);
    let head = 0;
    while (rows[head]?.every((c) => c.heads) === true) head++;
    const wordsIn = (c: Slot, row: number): readonly PrintedWord[] => {
      const words = inCell.get(c.element) ?? [];
      return row < head ? drawnOnce(words) : words;
    };
    const caption = captions.get(table) ?? [];
    const { cells, doubts } = placedCells(rows.map((r, row) => r.map((c) => ({ ...c, words: wordsIn(c, row) }))));
    if (!isTable(cells)) return [];
    const pages = cells.flatMap((c) => c.words.map((w) => w.page));
    const kept = new Set(cells.flatMap((c) => c.words));
    return [
      {
        page: Math.min(...pages),
        last: Math.max(...pages),
        rows: Math.max(...cells.map((c) => c.row + c.rows)),
        cols: Math.max(...cells.map((c) => c.col + c.cols)),
        cells,
        head: head === 0 ? null : head,
        caption: caption.map(wordText).join(" "),
        lines: of,
        doubts,
        across: false,
        ruled: false,
        part: null,
        captioned: new Set(caption.map((w) => w.line)),
        again: rows.flatMap((r) => r.flatMap((c) => (inCell.get(c.element) ?? []).filter((w) => !kept.has(w)))),
      },
    ];
  });
}
