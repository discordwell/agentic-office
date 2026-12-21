// Words a fixed height cuts off: a table cell whose rows are each exactly so high (w:trHeight w:hRule="exact"), a
// text box of a fixed size, and a paragraph in a frame of an exact height. Word draws such a box at its height and
// cuts off what runs below it. Each is said only where the words need more than the box gives by more than the
// measure's band: a measured face's 2%, a substitute's 15% on the lines its breaks alone make.
import type { AnchorId } from "@agentic-office/types";
import type { BoundDoc } from "../anchors/bind.ts";
import {
  attr,
  child,
  children,
  gridWidths,
  type Named,
  type ObjectPiece,
  type WDoc,
  type WPara,
  type WRow,
  type WTable,
} from "../wml/index.ts";
import { intAttr } from "../wml/names.ts";
import { descendant } from "../wml/objects.ts";
import { blocksNeed, wordsIn, type Needs } from "./measure.ts";

export interface Drawn {
  readonly anchor: AnchorId;
  /** Which of its block's boxes it is in, "cell 2", "box 1", "frame", so a fault the base had there is known. */
  readonly place: string;
  readonly text: string;
  /** The words it holds, so a save that rewrites them and leaves the fault is said to have left it. */
  readonly words?: string;
}

const MEASURED_BAND = 0.02;
const SUBSTITUTE_BAND = 0.15;
/** Word's Normal Table: 0.075 in each side, none above or below. */
const SIDE = 108;
const EMU_PER_PT = 12_700;

const pts = (x: number): string => String(Math.round(x * 10) / 10);
const over = (n: Needs, has: number): boolean =>
  n.pt > has * (1 + (n.approximate ? SUBSTITUTE_BAND : MEASURED_BAND));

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

/** A row's exact height in twips, or null when it may grow; and the grid columns it skips before its first cell. */
function rowFacts(n: Named, row: WRow): { readonly exact: number | null; readonly before: number } {
  const skip = propsOf(n, child(n, row.at, "w:trPr"), "w:gridBefore");
  const before = skip < 0 ? 0 : (intAttr(n, skip, "w", "val") ?? 0);
  return { exact: row.height?.rule === "exact" ? Math.round(row.height.points * 20) : null, before };
}

/** Each row's cells by the grid column each starts at, from 0. */
function placed(n: Named, rows: readonly WRow[]) {
  return rows.map((row) => {
    const facts = rowFacts(n, row);
    let column = facts.before;
    const cells = row.cells.map((cell) => {
      const at = column;
      column += cell.span;
      return { cell, at };
    });
    return { ...facts, cells };
  });
}

/** The cells of one table whose words need more height than their exact rows give. */
function tableCut(
  wdoc: WDoc,
  n: Named,
  table: WTable,
  anchors: ReadonlyMap<WRow, AnchorId>,
): Drawn[] {
  const grid = gridWidths(n, table.at);
  const own = marginsIn(n, propsOf(n, child(n, table.at, "w:tblPr"), "w:tblCellMar"), {
    top: 0,
    bottom: 0,
    left: SIDE,
    right: SIDE,
  });
  const rows = placed(n, table.rows);
  const out: Drawn[] = [];
  rows.forEach((row, r) => {
    for (const { cell, at } of row.cells) {
      if (cell.vmerge === "continue") continue;
      let last = r;
      if (cell.vmerge === "restart")
        while (
          rows[last + 1]?.cells.some((x) => x.at === at && x.cell.vmerge === "continue") === true
        )
          last++;
      const heights = rows.slice(r, last + 1).map((x) => x.exact);
      if (heights.some((h) => h === null)) continue;
      const has = heights.reduce<number>((s, h) => s + (h ?? 0), 0) / 20;
      const m = marginsIn(n, propsOf(n, child(n, cell.at, "w:tcPr"), "w:tcMar"), own);
      const across = grid.slice(at, at + cell.span).reduce((s, w) => s + w, 0);
      const need = blocksNeed(
        wdoc.sheet,
        cell.blocks,
        (across - m.left - m.right) / 20,
        table.styleId,
      );
      if (need === null) continue;
      const total = { ...need, pt: need.pt + (m.top + m.bottom) / 20 };
      // A row a pending change deletes has no line of its own.
      const anchor = anchors.get(table.rows[r] as WRow);
      if (!over(total, has) || anchor === undefined) continue;
      const rowsSaid = last === r ? "a row" : `${last - r + 1} merged rows`;
      out.push({
        anchor,
        place: `cell ${at + 1}`,
        words: wordsIn(cell.blocks),
        text: `cell ${at + 1} needs ${total.lines} ${total.lines === 1 ? "line" : "lines"}, ${pts(total.pt)} pt, in ${rowsSaid} exactly ${pts(has)} pt high: Word cuts off its words below that, though ao look may draw them whole; write them in fewer lines, or merge the cell with the cells below it (⟨merged above⟩ in each)`,
      });
    }
  });
  return out;
}

/** Whether a drawing is a group of shapes or a canvas. */
const grouped = (n: Named, el: number): boolean =>
  descendant(n, el, "wpg:wgp") >= 0 || descendant(n, el, "wpc:wpc") >= 0;

/**
 * The text box's size and insets in points, when its shape keeps a fixed size; null when it grows or shrinks to fit, or
 * is one of several in a group, whose extent is the group's.
 */
function boxOf(n: Named, el: number): { readonly width: number; readonly height: number } | null {
  const extent = descendant(n, el, "wp:extent");
  const body = descendant(n, el, "wps:bodyPr");
  if (extent < 0 || body < 0 || grouped(n, el)) return null;
  const fits = children(n, body).some(
    (c) => n.name[c] === "a:spAutoFit" || n.name[c] === "a:normAutofit",
  );
  if (fits || attr(n, body, "", "wrap") === "none") return null;
  const emu = (el2: number, local: string, fallback: number): number =>
    intAttr(n, el2, "", local) ?? fallback;
  const [cx, cy] = [emu(extent, "cx", 0), emu(extent, "cy", 0)];
  const width = cx - emu(body, "lIns", 91_440) - emu(body, "rIns", 91_440);
  const height = cy - emu(body, "tIns", 45_720) - emu(body, "bIns", 45_720);
  return width > 0 && height > 0
    ? { width: width / EMU_PER_PT, height: height / EMU_PER_PT }
    : null;
}

const isBox = (p: { readonly k: string }): p is ObjectPiece =>
  p.k === "object" && (p as ObjectPiece).construct === "textbox";

type Said = Omit<Drawn, "anchor">;

/** A paragraph's text boxes of a fixed size whose words need more height than the box gives. */
function boxesCut(wdoc: WDoc, n: Named, boxes: readonly ObjectPiece[]): Said[] {
  return boxes.flatMap((p, k) => {
    const box = boxOf(n, p.el);
    const need = box === null ? null : blocksNeed(wdoc.sheet, p.inner, box.width);
    if (box === null || need === null || !over(need, box.height)) return [];
    return [
      {
        place: `box ${k + 1}`,
        words: wordsIn(p.inner),
        text: `a text box ${pts(box.height)} pt high holds words that need ${pts(need.pt)} pt: Word cuts off what runs below; write fewer words in it`,
      },
    ];
  });
}

/** A paragraph in a frame of an exact height whose words need more: its framePr's width and height, in points. */
function frameCut(wdoc: WDoc, n: Named, para: WPara): Said[] {
  const pPr = child(n, para.at, "w:pPr");
  const frame = propsOf(n, pPr, "w:framePr");
  if (frame < 0 || attr(n, frame, "w", "hRule") !== "exact") return [];
  const [w, h] = [intAttr(n, frame, "w", "w") ?? 0, intAttr(n, frame, "w", "h") ?? 0];
  const need = w > 0 && h > 0 ? blocksNeed(wdoc.sheet, [para], w / 20) : null;
  if (need === null || !over(need, h / 20)) return [];
  return [
    {
      place: "frame",
      words: wordsIn([para]),
      text: `its frame is exactly ${pts(h / 20)} pt high and its words need ${pts(need.pt)} pt: Word cuts off what runs below; write fewer words`,
    },
  ];
}

/** Every place of the document where a fixed height cuts off words, at the anchor of its row or paragraph. */
export function cutOff(bound: BoundDoc): Drawn[] {
  const wdoc = bound.view.wdoc;
  return bound.stories.flatMap((s, k) => {
    const n = wdoc.stories[k]?.named;
    if (n === undefined) return [];
    const blocks = s.story.blocks;
    const rows = new Map<WRow, AnchorId>();
    blocks.forEach((x, j) => {
      const a = s.anchors[j];
      if (x.source.k === "row" && x.source.cell === undefined && a !== undefined)
        rows.set(x.source.row, a);
    });
    // A floating box can show as a block of its own and in its paragraph's pieces: it is named once.
    const seen = new Set<number>();
    const fresh = (pieces: readonly { readonly k: string }[]): ObjectPiece[] =>
      pieces.filter(isBox).filter((x) => {
        if (seen.has(x.el)) return false;
        seen.add(x.el);
        return true;
      });
    return blocks.flatMap((b, i): Drawn[] => {
      const anchor = s.anchors[i];
      if (anchor === undefined) return [];
      if (b.source.k === "tbl") return tableCut(wdoc, n, b.source.table, rows);
      const said =
        b.source.k === "object"
          ? boxesCut(wdoc, n, fresh([b.source.piece]))
          : b.source.k === "p"
            ? [
                ...boxesCut(wdoc, n, fresh(b.source.para.pieces)),
                ...frameCut(wdoc, n, b.source.para),
              ]
            : [];
      return said.map((x) => ({ anchor, ...x }));
    });
  });
}
