// A slide's words in their colours on what is behind them: what each text piece's line says of its own, and those hard to
// read, of a text piece, its list's marks, a table's cells or a chart.
import type { PieceView } from "@agentic-office/contracts";
import type { ColorContext, PieceModel } from "@agentic-office/service/core/pml";
import { colorFacts, groundsOf, type BehindCtx, type WordsOn } from "./behind.ts";
import type { SlideFit } from "./drawn.ts";
import { faintCells } from "./faint-cells.ts";
import { faintCharts } from "./faint-charts.ts";
import { faintMarks } from "./faint-marks.ts";
import { faintOn, type Faint } from "./faint.ts";

interface Inked {
  readonly colors: ReadonlyMap<PieceModel, WordsOn>;
  readonly faint: readonly Faint[];
}

/** Slide `slide`, by the number people know it by, in its theme's `colors`. */
export function inkedOn(
  c: BehindCtx,
  slide: number,
  sf: SlideFit,
  colors: ColorContext,
  viewOf: (m: PieceModel) => PieceView | undefined,
): Inked {
  const grounds = groundsOf(c, sf, colors);
  const words = [faintOn, faintMarks].flatMap((of) => of(c.deck, slide, sf, colors, grounds, viewOf));
  const held = [faintCells, faintCharts].flatMap((of) => of(c, slide, sf, colors, viewOf));
  return { colors: colorFacts(c, sf, colors, grounds), faint: [...words, ...held] };
}
