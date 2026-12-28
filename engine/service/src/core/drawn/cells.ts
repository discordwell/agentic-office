// The cells of a table that cut their words off, or hold them by a hair (room.ts): level words in rows each exactly so
// high, and words that stand upright, whose row grows for its other cells and not for them.
import { heightWord } from "@agentic-office/contracts/marks";
import type { AnchorId } from "@agentic-office/types";
import type { StyleSheet } from "../styles/index.ts";
import { attr, child, gridWidths, type Named, type WCell, type WRow, type WTable } from "../wml/index.ts";
import { intAttr } from "../wml/names.ts";
import { blocksNeed, wordsIn } from "./measure.ts";
import { levelRoom, linesSaid, pts, SOONER, uprightRoom, type Drawn, type Held, type Upright } from "./room.ts";

/** Word's Normal Table: 0.075 in each side, none above or below. */
const SIDE = 108;

interface Sides {
  readonly top: number;
  readonly bottom: number;
  readonly left: number;
  readonly right: number;
}

/** A w:tblCellMar's or w:tcMar's sides, over `base`. */
function marginsIn(n: Named, el: number, base: Sides): Sides {
  if (el < 0) return base;
  const side = (names: readonly string[], was: number): number => {
    for (const name of names) {
      const s = child(n, el, name);
      const v = s < 0 ? null : intAttr(n, s, "w", "w");
      if (v !== null) return v;
    }
    return was;
  };
  return {
    top: side(["w:top"], base.top),
    bottom: side(["w:bottom"], base.bottom),
    left: side(["w:left", "w:start"], base.left),
    right: side(["w:right", "w:end"], base.right),
  };
}

const propsOf = (n: Named, el: number, name: string): number => (el < 0 ? -1 : child(n, el, name));

/** w:textDirection's values whose lines run up or down the page, transitional and strict. */
const UPRIGHT = new Set(["btLr", "tbRl", "tbRlV", "tbLrV", "lr", "rl", "rlV", "lrV"]);

interface Cell {
  readonly cell: WCell;
  /** The grid column it starts at, from 0. */
  readonly at: number;
  readonly upright: boolean;
  /** The rows it spans, from `row`. */
  readonly row: number;
  readonly rows: number;
  /** Its width and its margins, in points. */
  readonly across: number;
  readonly beside: number;
  readonly above: number;
}

/** What a table is measured by besides its own markup. */
export interface Page {
  readonly sheet: StyleSheet;
  /** The folder shows its rows' heights in mm. */
  readonly metric: boolean;
}

interface Table extends Page {
  readonly rows: readonly WRow[];
  readonly style: string | null;
  readonly cells: readonly Cell[];
}

/** The table's cells but those a cell above goes on into, each with its place and its rows. */
function tableOf({ sheet, metric }: Page, n: Named, table: WTable): Table {
  const grid = gridWidths(n, table.at);
  const own = marginsIn(n, propsOf(n, child(n, table.at, "w:tblPr"), "w:tblCellMar"), {
    top: 0,
    bottom: 0,
    left: SIDE,
    right: SIDE,
  });
  const placed = table.rows.map((row) => {
    const skip = propsOf(n, child(n, row.at, "w:trPr"), "w:gridBefore");
    let column = skip < 0 ? 0 : (intAttr(n, skip, "w", "val") ?? 0);
    return row.cells.map((cell) => {
      const at = column;
      column += cell.span;
      return { cell, at };
    });
  });
  const goesOn = (r: number, at: number): boolean =>
    placed[r]?.some((x) => x.at === at && x.cell.vmerge === "continue") === true;
  const cells = placed.flatMap((row, r) =>
    row.flatMap(({ cell, at }): Cell[] => {
      if (cell.vmerge === "continue") return [];
      let rows = 1;
      if (cell.vmerge === "restart") while (goesOn(r + rows, at)) rows++;
      const props = child(n, cell.at, "w:tcPr");
      const m = marginsIn(n, propsOf(n, props, "w:tcMar"), own);
      const turn = propsOf(n, props, "w:textDirection");
      const across = grid.slice(at, at + cell.span).reduce((s, w) => s + w, 0) / 20;
      const upright = turn >= 0 && UPRIGHT.has(attr(n, turn, "w", "val") ?? "");
      return [
        { cell, at, upright, row: r, rows, across, beside: (m.left + m.right) / 20, above: (m.top + m.bottom) / 20 },
      ];
    }),
  );
  return { sheet, rows: table.rows, style: table.styleId, metric, cells };
}

const spanned = (t: Table, c: Cell): readonly WRow[] => t.rows.slice(c.row, c.row + c.rows);

/** The height a cell's rows are drawn at, none of them growing; null where one may. */
function exactHeight(t: Table, c: Cell): number | null {
  const rows = spanned(t, c);
  return rows.every((r) => r.height?.rule === "exact") ? rows.reduce((s, r) => s + (r.height?.points ?? 0), 0) : null;
}

/**
 * The height an upright cell's rows are drawn at: each exactly so high, or as high as it is set at least and its level
 * cells need; null where one of those is not laid out.
 */
function drawnHeight(t: Table, c: Cell): number | null {
  const heights = spanned(t, c).map((row, k) => {
    if (row.height?.rule === "exact") return row.height.points;
    const level = t.cells.filter((x) => !x.upright && x.row <= c.row + k && x.row + x.rows > c.row + k);
    const needs = level.map((x) => {
      const need = blocksNeed(t.sheet, x.cell.blocks, x.across - x.beside, t.style);
      return need === null || (x.rows > 1 && wordsIn(x.cell.blocks) !== "") ? null : need.pt + x.above;
    });
    return needs.includes(null) ? null : Math.max(row.height?.points ?? 0, ...needs.map((h) => h ?? 0));
  });
  return heights.includes(null) ? null : heights.reduce<number>((s, h) => s + (h ?? 0), 0);
}

type Said = Pick<Drawn, "text" | "hair" | "level">;

function levelSaid(t: Table, c: Cell): Said | null {
  const high = exactHeight(t, c);
  if (high === null) return null;
  const held: Held = {
    sheet: t.sheet,
    blocks: c.cell.blocks,
    width: c.across - c.beside,
    height: high - c.above,
    table: t.style,
  };
  const tight = levelRoom(held);
  if (tight === null) return null;
  const rows = c.rows === 1 ? "a row" : `${c.rows} merged rows`;
  const takes = `${linesSaid(tight.lines)}, ${pts(tight.pt + c.above)} pt, in ${rows} exactly ${pts(high)} pt high`;
  if (tight.k === "cut")
    return {
      level: { pt: tight.pt + c.above, lines: tight.lines, high, rows: c.rows },
      text: `cell ${c.at + 1} needs ${takes}: Word cuts off its words below that, though ao look may draw them whole; make the row higher or its words smaller, or merge the cell with the cells below it (⟨merged above⟩ in each)`,
    };
  const own = heightWord({ points: high, rule: "atLeast" }, t.metric);
  const grows = c.rows === 1 ? `[${own}] before the row's first | lets it grow` : "make its rows higher, or its words smaller";
  return { hair: true, text: `cell ${c.at + 1} fits by a hair, and Word may cut its last line: ${takes}, and ${SOONER}; ${grows}` };
}

/** A length along rows, in the unit the folder shows their heights in; `up` to the next whole one. */
function along(t: Table, points: number, up = false): string {
  const size = t.metric ? (points * 25.4) / 72 : points;
  return `${up ? Math.ceil(size - 0.001) : pts(size)} ${t.metric ? "mm" : "pt"}`;
}

/** What a cell's upright words want: a higher row, or higher rows where it spans several. */
function higher(t: Table, c: Cell, u: Upright, high: number): string {
  const more = u.room + c.above;
  if (c.rows > 1) return `its rows ${along(t, more - high, true)} higher in all give them room`;
  const rule = t.rows[c.row]?.height?.rule === "exact" ? "" : "at least ";
  return `[height ${rule}${along(t, more, true)}] before the row's first | gives them room`;
}

function uprightSaid(t: Table, c: Cell): Said | null {
  const high = drawnHeight(t, c);
  if (high === null || high <= c.above) return null;
  const held: Held = {
    sheet: t.sheet,
    blocks: c.cell.blocks,
    width: c.across - c.beside,
    height: high - c.above,
    table: t.style,
  };
  const u = uprightRoom(held);
  if (u === null) return null;
  const takes = `${along(t, u.pt + c.above)} along ${c.rows === 1 ? "a row" : `${c.rows} merged rows`} ${along(t, high)} high`;
  const fix = higher(t, c, u, high);
  if (u.k === "hair")
    return {
      hair: true,
      text: `the upright words of cell ${c.at + 1} fit by a hair, and Word may cut their last letters: ${takes}; ${fix}`,
    };
  const past = u.shown ? "break off onto a line of their own" : "are cut off";
  return { text: `the upright words of cell ${c.at + 1} need ${takes}, which does not grow for them: their last letters ${past}; ${fix}` };
}

/** The cells of one table whose words have no room in their rows, or room by a hair. */
export function cellsCut(
  page: Page,
  n: Named,
  table: WTable,
  anchors: ReadonlyMap<WRow, AnchorId>,
): Drawn[] {
  const t = tableOf(page, n, table);
  return t.cells.flatMap((c) => {
    // A row a pending change deletes has no line of its own.
    const anchor = anchors.get(t.rows[c.row] as WRow);
    const said = anchor === undefined ? null : c.upright ? uprightSaid(t, c) : levelSaid(t, c);
    return said === null || anchor === undefined
      ? []
      : [{ anchor, place: `cell ${c.at + 1}`, words: wordsIn(c.cell.blocks), ...said }];
  });
}
