// The empty places a page prints for answers, read on a file with no form fields: a box, a row of boxes that take one
// character each, and a tick square, each named by the printed words that ask for it. A box is a closed region with no
// text in a column empty but for one heading, as a form's answer column; a table of figures has text in more of the
// column, so its blank cells are not places. A square is a small closed square, or a box character printed in the
// text. Without them, a form with no fields could take its answers only as notes beside its labels. A box that stands
// by itself is a place only where it stands as a form's does (asked.ts): a plan's buildings are boxes too.
import type { Rect } from "@agentic-office/types";
import { askedBoxes, type LoneBox } from "./asked.ts";
import { cellsOf, SLACK } from "./cells.ts";
import type { LineInfo, PlacedChar } from "./lines.ts";
import type { Drawn } from "./model.ts";

export interface PlaceFound {
  readonly kind: "box" | "boxes" | "square";
  /** Its inside, in display space. */
  readonly rect: Rect;
  /** A row of boxes: each box, left to right; else none. */
  readonly cells: readonly Rect[];
  /** The printed words that ask for it. */
  readonly label: string;
  /**
   * The size a value is written at or under: that of the printed words that ask for it, or the page's body text where
   * those are set smaller, as a form's labels often are.
   */
  readonly size: number;
  /** The baseline of the first line of those words where they share its row, which a value's first line is set on. */
  readonly level: number | null;
}

/** Box characters a form prints as a tick square: Unicode's, and Wingdings' through a symbol font's private codes. */
const SQUARES: ReadonlySet<string> = new Set([
  "☐",
  "□",
  "▢",
  "❏",
  "❐",
  "❑",
  "❒",
  "◻",
  "⬜",
  "",
  "",
  "",
]);
/** The least side of a box a word goes in: the least size an answer is set at, 6 pt, with its leading and its room. */
const BOX_LEAST = 8.9;
/** A tick square's sides, in points. */
const SQUARE_SIDE = { least: 5, most: 16 } as const;
/** The widest box of a row of character boxes, and the fewest boxes in such a row. */
const CHARACTER_BOX = 40;
const ROW_LEAST = 3;
/** The longest label a place is named by. */
const LABEL_MOST = 90;

interface Named {
  readonly label: string;
  readonly size: number;
  readonly level: number | null;
}
interface Page {
  readonly lines: readonly LineInfo[];
  readonly cells: readonly Rect[];
  /** Each cell's printed words; "" for an empty one. */
  readonly text: ReadonlyMap<Rect, string>;
  /** The cells of each pair of sides, top to bottom: cells share the drawn lines' positions exactly. */
  readonly columns: ReadonlyMap<string, readonly Rect[]>;
  readonly body: number;
}

const near = (a: number, b: number): boolean => Math.abs(a - b) <= SLACK;
const inside = (r: Rect, c: PlacedChar): boolean => {
  const x = (c.c.rect.x0 + c.c.rect.x1) / 2;
  const y = (c.c.rect.top + c.c.rect.bottom) / 2;
  return x > r.x0 && x < r.x1 && y > r.top && y < r.bottom;
};
const across = (r: Rect, l: LineInfo): boolean => {
  const mid = (r.top + r.bottom) / 2;
  return l.rect.top < mid && l.rect.bottom > mid;
};
const short = (s: string): string =>
  s.length <= LABEL_MOST ? s : `${s.slice(0, LABEL_MOST - 1).trimEnd()}…`;

/** Characters in their order along a line, a space where they stand apart. */
function wordsOf(chars: readonly PlacedChar[]): string {
  let out = "";
  let last: PlacedChar | null = null;
  for (const p of chars) {
    if (last !== null && p.from - last.to > 0.2 * Math.max(p.c.size, last.c.size)) out += " ";
    out += p.c.ch;
    last = p;
  }
  return out.trim();
}

const meets = (a: Rect, b: Rect): boolean =>
  a.x0 < b.x1 && b.x0 < a.x1 && a.top < b.bottom && b.top < a.bottom;

const textIn = (lines: readonly LineInfo[], r: Rect): string =>
  lines
    .filter((l) => meets(l.rect, r))
    .map((l) => wordsOf(l.chars.filter((c) => inside(r, c))))
    .filter((t) => t !== "")
    .join(" ");

const sizeIn = (pg: Page, r: Rect): number =>
  pg.lines.flatMap((l) => l.chars.filter((c) => inside(r, c)))[0]?.c.size ?? pg.body;

/** The baseline of the first upright line of printed words inside `r`. */
function firstBase(pg: Page, r: Rect): number | null {
  const bases = pg.lines
    .filter((l) => l.dir === 0 && l.chars.some((c) => inside(r, c)))
    .map((l) => l.base);
  return bases.length === 0 ? null : Math.min(...bases);
}

/** The cells above and below `c` that share its sides, in a column with no gap: its column of the table. */
function columnOf(pg: Page, c: Rect): Rect[] {
  const col = pg.columns.get(`${c.x0} ${c.x1}`) ?? [c];
  const at = col.indexOf(c);
  let [lo, hi] = [at, at];
  while (lo > 0 && near(col[lo - 1]?.bottom ?? -1e9, col[lo]?.top ?? 0)) lo--;
  while (hi + 1 < col.length && near(col[hi + 1]?.top ?? 1e9, col[hi]?.bottom ?? 0)) hi++;
  return col.slice(lo, hi + 1);
}

/**
 * An empty cell whose column is empty but for one heading above: a place for an answer. A table of figures has text
 * in more of the column, so its blank cells are not places.
 */
function asksFor(pg: Page, c: Rect): boolean {
  const filled = columnOf(pg, c).map((o) => (pg.text.get(o) ?? "") !== "");
  const first = filled.indexOf(false);
  return first >= 0 && first <= 1 && !filled.slice(first).some(Boolean);
}

function squareSized(r: Rect): boolean {
  const [w, h] = [r.x1 - r.x0, r.bottom - r.top];
  const [least, most] = [Math.min(w, h), Math.max(w, h)];
  return least >= SQUARE_SIDE.least && most <= SQUARE_SIDE.most && most <= 1.4 * least;
}

/** The nearest printed words left of `r` on its band: a filled cell's, or a line's words that no cell holds. */
function rowWords(pg: Page, r: Rect): (Named & { readonly end: number }) | null {
  const mid = (r.top + r.bottom) / 2;
  const cell = pg.cells
    .filter((c) => c.x1 <= r.x0 + SLACK && c.top < mid && c.bottom > mid && pg.text.get(c) !== "")
    .sort((a, b) => b.x1 - a.x1)[0];
  const free = pg.lines
    .filter((l) => across(r, l))
    .map((l) => ({
      l,
      chars: l.chars.filter(
        (c) => c.c.rect.x1 <= r.x0 + SLACK && !pg.cells.some((o) => inside(o, c)),
      ),
    }))
    .filter((x) => x.chars.length > 0)
    .sort((a, b) => (b.chars.at(-1)?.c.rect.x1 ?? 0) - (a.chars.at(-1)?.c.rect.x1 ?? 0))[0];
  const freeEnd = free?.chars.at(-1)?.c.rect.x1 ?? -1e9;
  if (cell !== undefined && cell.x1 >= freeEnd - SLACK)
    return { label: pg.text.get(cell) ?? "", size: sizeIn(pg, cell), level: firstBase(pg, cell), end: cell.x1 };
  return free === undefined
    ? null
    : {
        label: wordsOf(free.chars),
        size: free.l.size,
        level: free.l.dir === 0 ? free.l.base : null,
        end: freeEnd,
      };
}

/** The nearest filled cell above `c` in its column: the column's heading. */
function columnWords(pg: Page, c: Rect): string | null {
  const above = columnOf(pg, c).filter((o) => o.bottom <= c.top + SLACK);
  const head = above.reverse().find((o) => pg.text.get(o) !== "");
  return head === undefined ? null : (pg.text.get(head) ?? null);
}

/** The line just above `r` that reaches over it, within two and a half of its own sizes. */
const lineAbove = (pg: Page, r: Rect): LineInfo | undefined =>
  pg.lines
    .filter(
      (l) =>
        l.rect.bottom <= r.top + SLACK &&
        r.top - l.rect.bottom <= 2.5 * l.size &&
        l.rect.x0 < r.x1 &&
        r.x0 < l.rect.x1,
    )
    .sort((a, b) => b.rect.bottom - a.rect.bottom)[0];

/** The nearest line that ends left of `r` and is level with some of it, as words beside the top of a high box. */
const lineBeside = (pg: Page, r: Rect): LineInfo | undefined =>
  pg.lines
    .filter((l) => {
      const mid = (l.rect.top + l.rect.bottom) / 2;
      return l.dir === 0 && l.rect.x1 <= r.x0 + SLACK && mid > r.top && mid < r.bottom;
    })
    .sort((a, b) => b.rect.x1 - a.rect.x1 || a.rect.top - b.rect.top)[0];

/** A box named by its row's words and its column's heading, else by the line printed just above it or beside it. */
function boxLabel(pg: Page, r: Rect): Named {
  const row = rowWords(pg, r);
  const col = columnWords(pg, r);
  if (row !== null)
    return {
      label: col === null ? row.label : `${row.label} · ${col}`,
      size: row.size,
      level: row.level,
    };
  if (col !== null) return { label: col, size: sizeIn(pg, r), level: null };
  const by = lineAbove(pg, r) ?? lineBeside(pg, r);
  return { label: by?.text ?? "", size: by?.size ?? pg.body, level: null };
}

/** Runs of ROW_LEAST or more narrow boxes of one width side by side on one band, each headed by a character or two. */
function characterRows(pg: Page, boxes: readonly Rect[]): Rect[][] {
  const narrow = boxes
    .filter((b) => b.x1 - b.x0 <= CHARACTER_BOX)
    .sort((a, b) => a.top - b.top || a.x0 - b.x0);
  const runs: Rect[][] = [];
  for (const b of narrow) {
    const run = runs.at(-1);
    const last = run?.at(-1);
    const joins =
      last !== undefined &&
      near(last.top, b.top) &&
      near(last.bottom, b.bottom) &&
      near(last.x1, b.x0) &&
      near(last.x1 - last.x0, b.x1 - b.x0);
    if (run !== undefined && joins) run.push(b);
    else runs.push([b]);
  }
  return runs.filter(
    (r) => r.length >= ROW_LEAST && r.every((b) => (columnWords(pg, b) ?? "").length <= 2),
  );
}

/** A row of character boxes, named by the words of its row or its heading row, then each box's heading. */
function rowPlace(pg: Page, run: readonly Rect[]): PlaceFound {
  const first = run[0] ?? { x0: 0, top: 0, x1: 0, bottom: 0 };
  const last = run.at(-1) ?? first;
  const heads = run.map((b) => columnWords(pg, b) ?? "");
  const headRow = pg.cells.find((c) => near(c.bottom, first.top) && near(c.x0, first.x0));
  const words = rowWords(pg, first) ?? (headRow === undefined ? null : rowWords(pg, headRow));
  const guide = heads.every((h) => h === "") ? "" : heads.join(" ");
  return {
    kind: "boxes",
    rect: { x0: first.x0, top: first.top, x1: last.x1, bottom: last.bottom },
    cells: run,
    label: short([words?.label ?? "", guide].filter((x) => x !== "").join(": ")),
    size: words?.size ?? pg.body,
    level: null,
  };
}

const isSquare = (c: PlacedChar): boolean => SQUARES.has(c.c.ch);

/**
 * A square's words: those after it on its band of the page, up to the next square there, after the words before the
 * band's first square, which ask the question its squares answer.
 */
function squareLabel(pg: Page, sq: Rect, squares: readonly Rect[]): Named {
  const band = pg.lines.filter((l) => across(sq, l));
  const chars = band
    .flatMap((l) => l.chars)
    .filter((c) => !isSquare(c))
    .sort((a, b) => a.c.rect.x0 - b.c.rect.x0);
  const others = squares.filter((o) => o !== sq && o.top < sq.bottom && sq.top < o.bottom);
  const next = Math.min(...others.map((o) => o.x0).filter((x) => x > sq.x0), Infinity);
  const first = Math.min(sq.x0, ...others.map((o) => o.x0));
  const own = wordsOf(chars.filter((c) => c.c.rect.x0 >= sq.x1 - SLACK && c.c.rect.x1 <= next));
  const lead = wordsOf(chars.filter((c) => c.c.rect.x1 <= first + SLACK));
  return {
    label: [lead, own].filter((x) => x !== "").join(" · "),
    size: band[0]?.size ?? pg.body,
    level: null,
  };
}

/** `c` shares a side with another cell, as a table's or a grid's cells do. */
const joined = (pg: Page, c: Rect): boolean =>
  columnOf(pg, c).length > 1 ||
  pg.cells.some((o) => near(o.top, c.top) && near(o.bottom, c.bottom) && (near(o.x1, c.x0) || near(o.x0, c.x1)));

/** The words beside a box that stands by itself, and the line just above it. */
function words(pg: Page, r: Rect): Pick<LoneBox, "beside" | "above"> {
  const row = rowWords(pg, r);
  const [above, side] = [lineAbove(pg, r), lineBeside(pg, r)];
  const beside = row ?? (side === undefined ? null : { label: side.text, size: side.size, end: side.rect.x1 });
  return {
    beside: beside === null ? null : { text: beside.label, size: beside.size, end: beside.end },
    above: above === undefined ? null : { text: above.text, size: above.size, start: above.rect.x0 },
  };
}

/** The printed box characters of the page's lines, by their glyph's box. */
const glyphSquares = (lines: readonly LineInfo[]): Rect[] =>
  lines.flatMap((l) => l.chars.filter(isSquare).map((c) => c.c.rect));

const named = (x: Named): Named => ({ label: short(x.label), size: x.size, level: x.level });

/** The page's places for answers, top to bottom and left to right. */
export function placesOf(
  strokes: readonly Drawn[],
  lines: readonly LineInfo[],
  body: number,
): PlaceFound[] {
  const cells = cellsOf(strokes);
  const text = new Map(cells.map((c) => [c, textIn(lines, c)] as const));
  const columns = new Map<string, Rect[]>();
  for (const c of cells) {
    const k = `${c.x0} ${c.x1}`;
    const col = columns.get(k);
    if (col === undefined) columns.set(k, [c]);
    else col.push(c);
  }
  const pg: Page = { lines, cells, text, columns, body };
  const empty = cells.filter((c) => text.get(c) === "" && asksFor(pg, c));
  const drawnSquares = empty.filter(squareSized);
  // A box narrower than a square's least side is a rule's outline, as a quote bar's, with no room for a word.
  const boxes = empty.filter(
    (c) => !squareSized(c) && Math.min(c.x1 - c.x0, c.bottom - c.top) >= SQUARE_SIDE.least,
  );
  const rows = characterRows(pg, boxes);
  const inRow = new Set(rows.flat());
  const squares = [
    ...drawnSquares,
    ...glyphSquares(lines).filter((g) => !drawnSquares.some((d) => meets(d, g))),
  ];
  const roomy = boxes.filter((b) => !inRow.has(b) && Math.min(b.x1 - b.x0, b.bottom - b.top) >= BOX_LEAST);
  const lone = roomy.flatMap((b): LoneBox[] => (joined(pg, b) ? [] : [{ rect: b, ...words(pg, b) }]));
  const asked = askedBoxes(lone, squares.length + rows.length + roomy.length - lone.length);
  const out: PlaceFound[] = [
    ...roomy
      .filter((b) => asked.has(b) || !lone.some((l) => l.rect === b))
      .map((rect) => ({ kind: "box" as const, rect, cells: [], ...named(boxLabel(pg, rect)) })),
    ...rows.map((r) => rowPlace(pg, r)),
    ...squares.map((rect) => ({
      kind: "square" as const,
      rect,
      cells: [],
      ...named(squareLabel(pg, rect, squares)),
    })),
  ];
  return out
    .map((p) => ({ ...p, size: Math.max(p.size, body) }))
    .sort((a, b) => a.rect.top - b.rect.top || a.rect.x0 - b.rect.x0);
}
