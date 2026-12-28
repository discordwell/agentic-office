// Two texts drawn over each other at nearly one height, as a caption over the last line of a large headline: the
// reader groups characters by baseline and orders them along it, so their letters come as one mixed line, where
// neither text is found and the small one's part is as tall as the large one's. The file draws one text after the
// other, which tells them apart.
import type { ObjRef } from "@agentic-office/types";
import { linesOf, type EngineChar, type LineInfo, type PlacedChar } from "./lines.ts";

/**
 * The order two characters are drawn in: by the object that draws each, then within it. PDFium's own index follows the
 * line where two objects share one, whichever was drawn first.
 */
export const asDrawn = (a: PlacedChar, b: PlacedChar): number => a.c.obj - b.c.obj || a.i - b.i;

/** Two stretches of a line that cover each other by no more than this, in points, stand side by side. */
const TOUCH = 2;

interface Stretch {
  readonly from: number;
  readonly to: number;
}

const between = (a: Stretch, b: Stretch): number => Math.max(a.from, b.from) - Math.min(a.to, b.to);

const extent = (run: readonly PlacedChar[]): Stretch => ({
  from: Math.min(...run.map((p) => p.from)),
  to: Math.max(...run.map((p) => p.to)),
});

/**
 * A line's characters by the text they were drawn in: one group for a line whose stretches, each drawn letter by
 * letter from the one before, stand side by side; a stretch drawn over one already there starts a group.
 */
function drawnApart(line: readonly PlacedChar[]): readonly (readonly PlacedChar[])[] {
  const stretches: PlacedChar[][] = [];
  for (const p of [...line].sort(asDrawn)) {
    const run = stretches.at(-1);
    const last = run?.at(-1);
    if (run !== undefined && last !== undefined && between(last, p) <= p.c.size) run.push(p);
    else stretches.push([p]);
  }
  const texts: PlacedChar[][][] = [];
  for (const s of stretches) {
    const text = texts.at(-1);
    const over = text?.some((x) => between(extent(x), extent(s)) < -TOUCH) ?? true;
    if (text === undefined || over) texts.push([s]);
    else text.push(s);
  }
  return texts.map((t) => t.flat());
}

/** A page's lines, as linesOf reads them, with each of the lines `mixed` picks parted into the texts drawn over one another in it. */
export function linesDrawnApart(
  chars: readonly EngineChar[],
  placed: readonly PlacedChar[],
  fonts: ReadonlyMap<ObjRef, string> | null,
  mixed: (line: LineInfo) => boolean = () => true,
): LineInfo[] {
  return linesOf(chars, placed, fonts).flatMap((l) => {
    const texts = mixed(l) ? drawnApart(l.chars) : [];
    return texts.length <= 1 ? [l] : texts.flatMap((t) => linesOf(chars, t, fonts));
  });
}
