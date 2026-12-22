// An axis title that states no size of its own draws at the one the chart states for all its texts, which a script that
// sizes the labels alone leaves as it was. In a small chart its words then run past their side of it, where a program
// wraps or cuts them, or they stand far larger than every other text there, in the room of the plot. Where the chart
// states no size either, each program takes its own, and nothing is told.
import { emsOf, nearFace } from "../fit/near.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { sideOf } from "./axis-title.ts";
import type { Frame } from "./label-room.ts";
import type { ChartRead } from "./model.ts";
import { chartTextSizes } from "./text-sizes.ts";

export interface UnsizedTitle {
  readonly text: string;
  /** Hundredths of a point, as the chart draws it. */
  readonly sz: number;
  /** The side its words are longer than, the whole chart's width or height; null where they fit, and are too large all the same. */
  readonly past: "wide" | "high" | null;
  /** Whether the chart's other texts all state a size, and each is far smaller. */
  readonly larger: boolean;
}

/** A text this many times as large as every other of its chart is far larger. */
const LARGER = 1.5;
/** A chart is small where a line of the title takes more than this share of it, of which a line is so many times its size. */
const SMALL = 0.08;
const LINE = 1.2;

/** The axis titles that state no size and draw too large for a chart in `frame`. */
export function unsizedTitles(t: XmlTokens, read: ChartRead, frame: Frame): UnsizedTitle[] {
  const sizes = chartTextSizes(t, read);
  const others = sizes.filter((s) => !s.part.endsWith("axis title"));
  return read.axes.flatMap((axis): UnsizedTitle[] => {
    const text = axis.title?.text.trim() ?? "";
    const size = sizes.find((s) => s.part === `${axis.kind} axis title`);
    if (axis.deleted || text === "" || size?.from !== "chart") return [];
    const upright = /^[lr]$/u.test(sideOf(t, axis.el) ?? "");
    const [side, across] = upright ? [frame.h, frame.w] : [frame.w, frame.h];
    const past = (emsOf(text, nearFace("Calibri", false, false)) * size.sz) / 100 > side;
    const larger = others.length > 0 && others.every((o) => o.from === "own" && o.sz * LARGER <= size.sz);
    if (!past && !(larger && (size.sz / 100) * LINE > SMALL * across)) return [];
    return [{ text, sz: size.sz, past: past ? (upright ? "high" : "wide") : null, larger }];
  });
}
