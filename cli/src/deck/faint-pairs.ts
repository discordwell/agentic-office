// The pairs of colours, words on what is behind them, that a deck shows and that are hard to read: in a deck made in its
// look they are that look, and no fault a save made.
import { contrast } from "@agentic-office/service/core/checks";
import type { ColorContext, DeckModel } from "@agentic-office/service/core/pml";
import { groundsOf, type BehindCtx } from "./behind.ts";
import { slideFit } from "./drawn.ts";
import { cellsIn } from "./faint-cells.ts";
import { inksOf, LEAST } from "./faint.ts";

/** Each as `C9A24B on F4EEE6`, of the slides of `deck` and their tables. */
export function faintPairs(deck: DeckModel, c: BehindCtx, colorsOf: (slide: number) => ColorContext | null): string[] {
  const out = new Set<string>();
  deck.slides.forEach((_, i) => {
    const sf = slideFit(deck, i);
    const colors = colorsOf(i);
    if (sf === null || colors === null) return;
    const grounds = groundsOf(c, sf, colors);
    for (const [p, path] of sf.all) {
      for (const x of cellsIn(deck, sf, colors, c.xml, p, path).faint) out.add(`${x.ink.rgb} on ${x.fill}`);
      const on = grounds.get(p)?.on;
      if (on === undefined || on.rgb === null || on.from !== null) continue;
      for (const ink of inksOf(deck, sf, { piece: path }, p.text)) if (contrast(ink.rgb, on.rgb) < LEAST[ink.size]) out.add(`${ink.rgb} on ${on.rgb}`);
    }
  });
  return [...out];
}
