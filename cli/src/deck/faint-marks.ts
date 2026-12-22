// List marks in a colour of their own that is too close to what is behind them: a number, which is read, as its words are
// judged (faint.ts); a bullet, which only marks a line, where it all but vanishes, under 2 to 1. No line of a slide's
// file holds a mark's colour, so a piece has no ⚑ for it: deck.md's line of faint words names it.
import type { PieceView } from "@agentic-office/contracts";
import { contrast } from "@agentic-office/service/core/checks";
import {
  drawColor,
  effectivePara,
  effectiveRun,
  type ColorContext,
  type DeckModel,
  type PieceModel,
  type TextAt,
} from "@agentic-office/service/core/pml";
import type { Ground } from "./behind.ts";
import type { SlideFit } from "./drawn.ts";
import { LEAST, type Faint } from "./faint.ts";

const LEAST_BULLET = 2;

/** Slide `slide`'s pieces with a bullet or a number that is hard to see, each once. */
export function faintMarks(
  deck: DeckModel,
  slide: number,
  sf: SlideFit,
  colors: ColorContext,
  grounds: ReadonlyMap<PieceModel, Ground>,
  viewOf: (m: PieceModel) => PieceView | undefined,
): Faint[] {
  return sf.all.flatMap(([p, path]) => {
    const [v, on] = [viewOf(p), grounds.get(p)?.on];
    const behind = on?.from === null ? on.rgb : null;
    if (v === undefined || behind === null || p.text === null) return [];
    for (const [n, para] of p.text.paragraphs.entries()) {
      const j = para.runs.findIndex((r) => r.kind === "text" && r.text.trim() !== "");
      if (j < 0) continue;
      const mark = markOf(deck, sf, { piece: path }, n, j, colors);
      if (mark === null || contrast(mark.rgb, behind) >= mark.least) continue;
      const look = `list ${mark.what} ${mark.rgb} on ${behind}`;
      return [{ anchor: v.anchor, slide, look, ratio: contrast(mark.rgb, behind), size: mark.size, flag: null }];
    }
    return [];
  });
}

interface Mark {
  readonly rgb: string;
  readonly what: "numbers" | "bullets";
  readonly size: Faint["size"];
  readonly least: number;
}

/** The mark of paragraph `n` where it draws one in a colour other than that of its words, whose first run is `j`. */
function markOf(deck: DeckModel, sf: SlideFit, at: TextAt, n: number, j: number, colors: ColorContext): Mark | null {
  try {
    const { bullet, markColor } = effectivePara(deck, sf.slide, at, n);
    if (markColor === undefined || (bullet.kind !== "auto" && bullet.kind !== "char")) return null;
    const run = effectiveRun(deck, sf.slide, at, n, j);
    const { rgb } = drawColor(markColor, colors);
    if (rgb === run.color.rgb) return null;
    const size = run.sizePt >= (run.bold ? 14 : 18) ? "large" : "small";
    return bullet.kind === "auto"
      ? { rgb, what: "numbers", size, least: LEAST[size] }
      : { rgb, what: "bullets", size, least: LEAST_BULLET };
  } catch {
    // A paragraph the chain cannot reach is left out: its colours are not known here.
    return null;
  }
}
