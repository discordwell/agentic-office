// A new deck's cover carries a graphic of its own beside its words, in every starter theme: shapes right of every
// placeholder, filling a square region at least 3 in on a side, in the theme's accent1 with one in accent2, the
// colour a deck marks what to notice in. Expected values are the rule's: the placeholders' boxes and the layout's own
// shapes as the deck reads them.
import { describe, expect, it } from "vitest";
import type { Box } from "@agentic-office/types";
import { DEFAULT_LIMITS, openPackage } from "../opc/index.ts";
import { readDeck } from "../pml/index.ts";
import { DECK_THEMES } from "./pptx-themes.ts";
import { pptxStarter } from "./pptx.ts";

const IN = 914_400;
const right = (b: Box): number => b.x + b.w;

describe("a new deck's cover", () => {
  it.each(DECK_THEMES)(
    "in the %s theme carries a graphic right of its words, in accent1 with one shape in accent2",
    (theme) => {
      const opened = openPackage(pptxStarter(theme), DEFAULT_LIMITS, ["presentation"]);
      if (!opened.ok) throw new Error(opened.refusal.reason);
      const read = readDeck(opened.doc);
      if (!read.ok) throw new Error(read.refusal.reason);
      const cover = read.model.masters[0]?.layouts.find((l) => l.name === "Title Slide");
      const words = (cover?.placeholders ?? []).flatMap((p) => (p.box === null ? [] : [p.box]));
      const edge = Math.max(...words.map(right));
      const art = (cover?.shapes ?? []).filter((s) => s.box !== null && s.box.x >= edge);
      const boxes = art.flatMap((s) => (s.box === null ? [] : [s.box]));
      const slots = art.map((s) =>
        typeof s.fill === "object" && "slot" in s.fill ? s.fill.slot : String(s.fill),
      );
      const [x0, y0] = [Math.min(...boxes.map((b) => b.x)), Math.min(...boxes.map((b) => b.y))];
      const [x1, y1] = [Math.max(...boxes.map(right)), Math.max(...boxes.map((b) => b.y + b.h))];
      expect({
        words: words.length,
        wide: x1 - x0 >= 3 * IN,
        tall: y1 - y0 >= 3 * IN,
        marked: slots.filter((s) => s === "accent2").length,
        rest: new Set(slots.filter((s) => s !== "accent2")),
      }).toEqual({ words: 3, wide: true, tall: true, marked: 1, rest: new Set(["accent1"]) });
    },
  );
});
