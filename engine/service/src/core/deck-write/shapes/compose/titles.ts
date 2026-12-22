// A composed row's or part's title: one bold line in the title colour (light on a dark slide) over its pieces, in an
// unfilled text box, so no overlap flag fires on it.
import type { Box, Emu, ShapeWords } from "@agentic-office/types";
import type { Paint } from "../paint.ts";
import type { SpSpec } from "../xml.ts";
import { BASE, IN, pt } from "./looks.ts";

export function titleSpec(
  said: ShapeWords,
  w: number,
  k: number,
  at?: Box,
  id = 1,
  color: Paint = { ref: "tx2" },
): SpSpec {
  return {
    id,
    name: `TextBox ${id - 1}`,
    prst: "rect",
    box: at ?? { x: 0 as Emu, y: 0 as Emu, w: Math.floor(w) as Emu, h: (2 * IN) as Emu },
    fill: "none",
    line: null,
    paras: [{ ...said, sizePt: pt(BASE.title, k), bold: true, color, align: "l" }],
    anchor: "t",
    textBox: true,
    insets: { l: 0, t: 0, r: 0, b: 0 },
  };
}
