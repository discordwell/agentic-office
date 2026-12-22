// The pairs of colours, words on what is behind them, that a deck shows and that are hard to read: in a deck made in its
// look they are that look, and no fault a save made. And the slides where some pieces are dimmed beside one like them.
import { contrast } from "@agentic-office/service/core/checks";
import type { ColorContext, DeckModel } from "@agentic-office/service/core/pml";
import { groundsOf, type BehindCtx } from "./behind.ts";
import { slideFit } from "./drawn.ts";
import { cellsIn } from "./faint-cells.ts";
import { chartFaints } from "./faint-charts.ts";
import { inksOf, LEAST, litBeside, type Worded } from "./faint.ts";

export interface FaintShown {
  /** Each as `C9A24B on F4EEE6`, of the slides of the deck and their tables. */
  readonly pairs: readonly string[];
  /** The slides, from 0, that dim a piece beside a lit one like it. */
  readonly dimmed: ReadonlySet<number>;
}

export function faintPairs(deck: DeckModel, c: BehindCtx, colorsOf: (slide: number) => ColorContext | null): FaintShown {
  const out = new Set<string>();
  const dimmed = new Set<number>();
  deck.slides.forEach((_, i) => {
    const sf = slideFit(deck, i);
    const colors = colorsOf(i);
    if (sf === null || colors === null) return;
    const grounds = groundsOf(c, sf, colors);
    const worded: Worded[] = [];
    for (const [at, [p, path]] of sf.all.entries()) {
      for (const x of cellsIn(c, sf, colors, at).faint) out.add(`${x.ink.rgb} on ${x.on}`);
      for (const x of chartFaints(c, sf, colors, at)) out.add(`${x.rgb} on ${x.on}`);
      const on = grounds.get(p)?.on;
      if (on === undefined || on.rgb === null || on.from !== null) continue;
      const inks = inksOf(deck, sf, { piece: path }, p.text);
      worded.push({ kind: `${p.kind} ${p.geometry ?? ""}`, box: p.box, rgb: on.rgb, inks });
      for (const ink of inks) if (contrast(ink.rgb, on.rgb) < LEAST[ink.size]) out.add(`${ink.rgb} on ${on.rgb}`);
    }
    if (worded.some((x) => litBeside(x, worded) !== undefined)) dimmed.add(i);
  });
  return { pairs: [...out], dimmed };
}
