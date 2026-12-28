// Words a fixed height cuts off, or holds by less than Word may need (room.ts): a table's cell (cells.ts), a text box of
// a fixed size, and a paragraph in a frame of an exact height. Word draws such a box at its height and cuts off what
// runs past it. Cut is said only where the words need more than the box gives by more than the measure's band: a
// measured face's 2%, a substitute's 15% on the lines its breaks alone make.
import type { AnchorId } from "@agentic-office/types";
import type { BoundDoc, BoundStory } from "../anchors/bind.ts";
import { keptByRun } from "../kept.ts";
import type { StyleSheet } from "../styles/index.ts";
import {
  attr,
  child,
  children,
  metricPage,
  type Named,
  type ObjectPiece,
  type WPara,
  type WRow,
} from "../wml/index.ts";
import { intAttr } from "../wml/names.ts";
import { descendant } from "../wml/objects.ts";
import { cellsCut, type Page } from "./cells.ts";
import { wordsIn } from "./measure.ts";
import { levelRoom, linesSaid, pts, SOONER, uprightRoom, type Drawn, type Held } from "./room.ts";

const EMU_PER_PT = 12_700;

/** Whether a drawing is a group of shapes or a canvas. */
const grouped = (n: Named, el: number): boolean =>
  descendant(n, el, "wpg:wgp") >= 0 || descendant(n, el, "wpc:wpc") >= 0;

type Said = Omit<Drawn, "anchor">;

interface Box {
  readonly width: number;
  readonly height: number;
  /** Whether its words run up or down it. */
  readonly upright: boolean;
}

/** a:bodyPr's vert values that set its words level. */
const LEVEL = new Set(["horz", "wordArtVert", "wordArtVertRtl"]);

/**
 * The text box's room for words in points, when its shape keeps a fixed size; null when it grows or shrinks to fit, or
 * is one of several in a group, whose extent is the group's.
 */
function boxOf(n: Named, el: number): Box | null {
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
  const upright = !LEVEL.has(attr(n, body, "", "vert") ?? "horz");
  return width > 0 && height > 0
    ? { width: width / EMU_PER_PT, height: height / EMU_PER_PT, upright }
    : null;
}

const isBox = (p: { readonly k: string }): p is ObjectPiece =>
  p.k === "object" && (p as ObjectPiece).construct === "textbox";

/** What is said of a box's words, null where they have room. `box`: it and its height; `cut`: what cuts level ones. */
function heldSaid(
  held: Held,
  upright: boolean,
  box: string,
  cut: (pt: string) => string,
): Pick<Drawn, "text" | "hair" | "level"> | null {
  if (upright) {
    const u = uprightRoom(held);
    if (u === null) return null;
    const along = `${pts(u.pt)} pt along ${box}`;
    return u.k === "hair"
      ? { hair: true, text: `its upright words fit by a hair, and Word may cut their last letters: ${along}; make it longer, or its words smaller` }
      : { text: `its upright words need ${along}: their last letters ${u.shown ? "break off onto a line of their own" : "are cut off"}; make it longer, or its words smaller` };
  }
  const tight = levelRoom(held);
  if (tight === null) return null;
  return tight.k === "hair"
    ? { hair: true, text: `its words fit by a hair, and Word may cut their last line: ${linesSaid(tight.lines)}, ${pts(tight.pt)} pt, in ${box}, and ${SOONER}; make it higher, or its words smaller` }
    : { text: cut(pts(tight.pt)), level: { pt: tight.pt, lines: tight.lines, high: held.height, rows: 0 } };
}


/** A paragraph's text boxes of a fixed size whose words have no room there, or room by a hair. */
function boxesCut(sheet: StyleSheet, n: Named, boxes: readonly ObjectPiece[]): Said[] {
  return boxes.flatMap((p, k) => {
    const box = boxOf(n, p.el);
    if (box === null) return [];
    const high = `a text box ${pts(box.height)} pt high`;
    const said = heldSaid(
      { sheet, blocks: p.inner, width: box.width, height: box.height },
      box.upright,
      high,
      (pt) => `${high} holds words that need ${pt} pt: Word cuts off what runs below; make it higher, or its words smaller`,
    );
    return said === null ? [] : [{ place: `box ${k + 1}`, words: wordsIn(p.inner), ...said }];
  });
}

/** The same of a paragraph in a frame of an exact height, by its framePr's width and height. */
function frameCut(sheet: StyleSheet, n: Named, para: WPara): Said[] {
  const pPr = child(n, para.at, "w:pPr");
  const frame = pPr < 0 ? -1 : child(n, pPr, "w:framePr");
  if (frame < 0 || attr(n, frame, "w", "hRule") !== "exact") return [];
  const [w, h] = [intAttr(n, frame, "w", "w") ?? 0, intAttr(n, frame, "w", "h") ?? 0];
  if (w <= 0 || h <= 0) return [];
  const high = `exactly ${pts(h / 20)} pt high`;
  const said = heldSaid(
    { sheet, blocks: [para], width: w / 20, height: h / 20 },
    false,
    `a frame ${high}`,
    (pt) => `its frame is ${high} and its words need ${pt} pt: Word cuts off what runs below; make it higher, or its words smaller`,
  );
  return said === null ? [] : [{ place: "frame", words: wordsIn([para]), ...said }];
}

/** Every place of the document where a fixed height cuts off words, at the anchor of its row or paragraph. */
export function cutOff(bound: BoundDoc): Drawn[] {
  const { sheet, stories } = bound.view.wdoc;
  const body = stories.find((s) => s.scope === "body")?.named;
  const page: Page = { sheet, metric: body !== undefined && metricPage(body) };
  return bound.stories.flatMap((s, k) => {
    const n = stories[k]?.named;
    if (n === undefined) return [];
    return [...cutBy(s.story.blocks, [s.anchors], [sheet, page.metric], (from, to) => cutFrom(page, n, s, from, to))].flat();
  });
}
const cutBy = keptByRun<readonly Drawn[]>();

/** The same of a story's blocks from one to another, which hold their tables and their paragraphs' boxes whole. */
function cutFrom(page: Page, n: Named, s: BoundStory, from: number, to: number): Drawn[] {
  const blocks = s.story.blocks.slice(from, to);
  const rows = new Map<WRow, AnchorId>();
  blocks.forEach((x, j) => {
    const a = s.anchors[from + j];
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
    const anchor = s.anchors[from + i];
    if (anchor === undefined) return [];
    if (b.source.k === "tbl") return cellsCut(page, n, b.source.table, rows);
    const said =
      b.source.k === "object"
        ? boxesCut(page.sheet, n, fresh([b.source.piece]))
        : b.source.k === "p"
          ? [
              ...boxesCut(page.sheet, n, fresh(b.source.para.pieces)),
              ...frameCut(page.sheet, n, b.source.para),
            ]
          : [];
    return said.map((x) => ({ anchor, ...x }));
  });
}
