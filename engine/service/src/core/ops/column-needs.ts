// What each column of a table needs across after a column add: its longest word, which no line breaks, and its
// longest line, each measured with pack 1's advances (core/fit) at the face, size, bold and italics of its runs, plus
// the cell's side margins. A flat guess of 0.6 em a character sizes figures wider than they draw and squeezes the
// columns of sentences beside them.
import type { MarkSpan } from "@agentic-office/types";
import { fallbackMetrics, packMetrics, parted, widestWord } from "../fit/index.ts";
import type { Break, Glyph } from "../fit/measure.ts";
import { NO_PROPS, type CellSides, type RunProps } from "../styles/index.ts";
import { child, sideMargin, type Named, type Piece, type WBlock } from "../wml/index.ts";
import { columnSlot, isCell } from "./table-column.ts";
import { shownRows, type GridRow, type GridSlot, type TableTarget } from "./table-grid.ts";
import type { ColumnNeed } from "./table-widths.ts";

type Char = readonly [string, RunProps];

const METRICS = packMetrics();
/** What Word draws a run in when no style names a face or a size: Times New Roman, 10 pt. */
const FACE = "Times New Roman";
const POINTS = 10;
/** Each side's cell margin when neither the cell nor the table sets one: Word's Normal Table, 0.075 in. */
const SIDE = 108;
/** A line breaks after these, as at a space: the hyphen and the dashes (core/fit/measure.ts). */
export const BREAK_AFTER: ReadonlySet<string> = new Set(["-", "‐", "‒", "–", "—", "―"]);

/** Whether a run's face is measured by its own widths, or by those of a face drawn as wide; not by a stand-in's. */
export const faceKnown = (p: RunProps): boolean =>
  METRICS.face(p.font ?? FACE, p.b === true, p.i === true, null).status !== "substitute";

/** A character's advance in twentieths of a point, in its run's face; one the face lacks, in its class's fallback. */
export function advance(ch: string, props: RunProps): number {
  const face = props.font ?? FACE;
  const [bold, italic] = [props.b === true, props.i === true];
  const own = METRICS.face(face, bold, italic, null).metrics;
  const cp = ch.codePointAt(0) ?? 0x20;
  const m = own.advance(cp) === null ? fallbackMetrics(face, bold, italic) : own;
  const half = Number(props.sz);
  const points = Number.isFinite(half) && half > 0 ? half / 2 : POINTS;
  return ((m.advance(cp) ?? m.unitsPerEm / 2) / m.unitsPerEm) * points * 20;
}

function breakOf(ch: string): Break {
  if (ch === "\n") return "forced";
  if (ch === " " || ch === "\t") return "space";
  return BREAK_AFTER.has(ch) ? "after" : "none";
}

/** The longest word and the longest line of `chars`, "\n" ending a line. */
function needOf(chars: Iterable<Char>): { readonly word: number; readonly line: number } {
  const all = [...chars];
  const glyphs = all.map(([ch, props]): Glyph => {
    const brk = breakOf(ch);
    return { w: brk === "forced" ? 0 : advance(brk === "space" ? " " : ch, props), lh: 0, brk };
  });
  let [line, longest] = [0, 0];
  for (const g of glyphs) {
    line = g.brk === "forced" ? 0 : line + g.w;
    longest = Math.max(longest, line);
  }
  return { word: widestWord(parted(glyphs, all.map(([ch]) => ch))), line: longest };
}

/** The width of `text` on one line in `props`, in whole twentieths of a point. */
export const lineWidth = (text: string, props: RunProps): number =>
  Math.ceil(needOf([...text].map((ch): Char => [ch, props])).line);

/** The characters a reader sees in `pieces`: deleted, moved-away and hidden text left out. */
export function* piecesChars(pieces: readonly Piece[]): Generator<Char> {
  for (const p of pieces) {
    if (p.k === "text") {
      const gone = p.revs.some((r) => r.kind === "del" || r.kind === "moveFrom");
      if (!gone && p.props.vanish !== true) for (const ch of p.text) yield [ch, p.props];
    } else if (p.k === "tab") yield ["\t", p.props];
    else if (p.k === "break") yield ["\n", p.props];
    else if (p.k === "field") yield* piecesChars(p.result);
    else if (p.k === "link" || p.k === "control") yield* piecesChars(p.children);
  }
}

/** A cell's characters, each paragraph a line; a nested table's are its own grid's. */
function* blocksChars(blocks: readonly WBlock[]): Generator<Char> {
  for (const b of blocks) {
    if (b.k === "sdt") yield* blocksChars(b.blocks);
    if (b.k !== "p") continue;
    yield* piecesChars(b.pieces);
    yield ["\n", NO_PROPS];
  }
}

/** A new cell's characters: in its row's look `props`, bold or italic where the agent marked them. */
function* markedChars(
  text: string,
  props: RunProps,
  spans: readonly MarkSpan[] = [],
): Generator<Char> {
  let at = 0;
  for (const ch of text) {
    const on = spans.filter((s) => s.from <= at && at < s.to).flatMap((s) => s.marks);
    yield [
      ch,
      {
        ...props,
        b: props.b === true || on.includes("b"),
        i: props.i === true || on.includes("i"),
      },
    ];
    at += ch.length;
  }
}

const marginsIn = (n: Named, el: number, pr: string, mar: string): number => {
  const props = child(n, el, pr);
  return props < 0 ? -1 : child(n, props, mar);
};

/** Cell `tc`'s left and right margins together: its own, else its table `tbl`'s, else its style's `styled` or Word's. */
export function sideMargins(n: Named, tbl: number, tc: number, styled: CellSides = {}): number {
  const own = marginsIn(n, tc, "w:tcPr", "w:tcMar");
  const table = marginsIn(n, tbl, "w:tblPr", "w:tblCellMar");
  const side = (names: readonly string[], of: number | undefined): number =>
    sideMargin(n, own, names) ?? sideMargin(n, table, names) ?? of ?? SIDE;
  return side(["w:left", "w:start"], styled.left) + side(["w:right", "w:end"], styled.right);
}

/** The look a new cell of `row` is measured in: the first text run's of the cell beside it, else of the row. */
function rowProps(row: GridRow, beside: GridSlot): RunProps {
  for (const s of [beside, ...row.cells]) {
    const first = blocksChars(s.w.blocks).next();
    if (first.done !== true && first.value[1] !== NO_PROPS) return first.value[1];
  }
  return NO_PROPS;
}

/**
 * Each column's need in the grid after new columns `columns` at grid column `at` (from 1), from every shown row's
 * single-column cells and the new texts, `marks` their marked spans by column and row, in whole twentieths of a
 * point. A kept column with no text counts its old width as its line, so it gives way with the others and is not
 * squeezed to its margins.
 */
export function columnNeeds(
  n: Named,
  t: TableTarget,
  old: readonly number[],
  at: number,
  columns: readonly (readonly string[])[],
  marks: readonly (readonly (readonly MarkSpan[])[] | undefined)[] = [],
  leaves: readonly boolean[] = [],
): ColumnNeed[] {
  const count = columns.length;
  const tbl = t.grid.w.at;
  const seen = Array.from({ length: old.length + count }, () => ({ word: 0, line: 0, side: 0 }));
  const take = (k: number, chars: Iterable<Char>, side: number): void => {
    const was = seen[k];
    const need = needOf(chars);
    if (was === undefined) return;
    seen[k] = {
      word: Math.max(was.word, need.word),
      line: Math.max(was.line, need.line),
      side: Math.max(was.side, side),
    };
  };
  shownRows(t.grid).forEach((row, r) => {
    for (const s of row.cells) {
      const k = s.column >= at ? s.column - 1 + count : s.column - 1;
      if (s.span === 1) take(k, blocksChars(s.w.blocks), sideMargins(n, tbl, s.w.at));
    }
    const slot = columnSlot(row, at, leaves[r]);
    if (!isCell(slot) || slot.k === "widen") return;
    const props = rowProps(row, slot.cell);
    const side = sideMargins(n, tbl, slot.cell.w.at);
    columns.forEach((texts, j) =>
      take(at - 1 + j, markedChars(texts[r] ?? "", props, marks[j]?.[r]), side),
    );
  });
  return seen.map((x, k) => {
    const kept = k < at - 1 ? k : k >= at - 1 + count ? k - count : -1;
    const side = x.side === 0 ? 2 * SIDE : x.side;
    const floor = Math.ceil(x.word) + side;
    const line = x.line === 0 && kept >= 0 ? (old[kept] ?? 0) : Math.ceil(x.line) + side;
    return { floor, natural: Math.max(floor, line) };
  });
}
