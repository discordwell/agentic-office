// The colours of a new chart on the slide it stands on. On a dark slide its greys of the text colour would be dim or
// glare: its texts take the colour the slide's own text reads in, its gridlines and axis lines that colour let faintly
// through, and a series whose accent is too near the slide's a lighter one of the same accent. A look taken from a chart
// of the deck keeps its colours where they read on this slide; between two light slides it is taken as it is.
import { ruleColour, type AxisLook, type Ground, type LineLook, type OnDark, type TextLook } from "../charts/index.ts";
import { firstColor } from "../pml/color.ts";
import type { ColorRef } from "@agentic-office/types";
import type { SlideModel } from "../pml/index.ts";
import { A } from "../pml/xml.ts";
import { tokenizeXml } from "../xml/tokenize.ts";
import type { LikeChart } from "./chart-like.ts";
import { backgroundOf, onDark, readsOnSlide, rgbOf, textOn } from "./shapes/paint.ts";
import type { DeckWork } from "./work.ts";

/** The theme colour of the slide's text, as it reads on the slide's background. */
function inkOf(w: DeckWork, slide: SlideModel): string {
  const ink = textOn(w, slide, "none");
  return ink === "none" ? "tx1" : ink.ref;
}

/** The theme colours of a slide and the one under its charts, white where its background is no one colour. */
export function groundOf(w: DeckWork, slide: SlideModel): Ground {
  return {
    colour: (slot) => rgbOf(w, slide, { ref: slot })?.toUpperCase() ?? null,
    under: (backgroundOf(w, slide) ?? "FFFFFF").toUpperCase(),
  };
}

/** The points from which words, and any drawn mark, need a contrast of 3 to 1 (WCAG 2). */
const LARGE = 18;
/** How much lighter an accent may be drawn, in thousandths of a percent, as PowerPoint's own tints of it are. */
const TINTS: readonly number[] = [0, 40_000, 60_000, 80_000];

/** How a chart is drawn on a dark slide: its texts' colour, and each accent as light as it needs to show; else null. */
export function darkLook(w: DeckWork, slide: SlideModel): OnDark | null {
  if (!onDark(w, slide)) return null;
  const shows = (slot: ColorRef, more: number): boolean => {
    const mods = more === 0 ? [] : [`lumMod=${100_000 - more}`, `lumOff=${more}`];
    return readsOnSlide(w, slide, { slot, mods }, LARGE, false);
  };
  const lighter = ([1, 2, 3, 4, 5, 6] as const).map(
    (k) => TINTS.find((more) => shows(`accent${k}`, more)) ?? 80_000,
  );
  return { ink: inkOf(w, slide), lighter };
}

/** The size, in points, a text draws at where neither it nor its chart states one: a title's 18, any other's 10. */
const TITLE_PT = 18;
const TEXT_PT = 10;

/**
 * A chart's look for a new one on `slide`: each text that would not read there, on or from a dark slide, in its ink, and
 * its lines, where one of the two slides is dark and the other light, as faint as this slide's own, its series in this
 * slide's colours. Between two light slides it is taken as it is.
 */
export function readable(w: DeckWork, slide: SlideModel, like: LikeChart): LikeChart {
  const from = w.state.deck.slides[like.slide - 1];
  if (!onDark(w, slide) && (from === undefined || !onDark(w, from))) return like;
  const { look } = like;
  const reads = (l: TextLook, pt: number): boolean => {
    const colour = l.colour ?? look.text.colour ?? `<a:schemeClr val="tx1"/>`;
    const r = tokenizeXml(`<a:solidFill xmlns:a="${A}">${colour}</a:solidFill>`);
    const c = r.ok ? firstColor(r.tokens, r.tokens.root) : null;
    const size = (l.sz ?? look.text.sz ?? pt * 100) / 100;
    return c === null || readsOnSlide(w, slide, c, size, l.bold ?? look.text.bold ?? false);
  };
  const ink = `<a:schemeClr val="${inkOf(w, slide)}"/>`;
  const lit = (l: TextLook, pt = TEXT_PT): TextLook => (reads(l, pt) ? l : { ...l, colour: ink });
  const lifted = (l: TextLook | null, pt = TEXT_PT): TextLook | null => (l === null ? null : lit(l, pt));
  const crossed = from === undefined || onDark(w, slide) !== onDark(w, from);
  const rule = ruleColour(onDark(w, slide) ? inkOf(w, slide) : null);
  const ruled = (l: LineLook | null): LineLook | null => (l === null || !crossed ? l : { ...l, colour: rule });
  const axis = (a: AxisLook | null): AxisLook | null =>
    a === null ? a : { ...a, line: ruled(a.line), gridlines: ruled(a.gridlines), text: lifted(a.text), title: lifted(a.title) };
  return {
    ...like,
    look: {
      ...look,
      text: lit(look.text),
      title: lifted(look.title, TITLE_PT),
      category: axis(look.category),
      value: axis(look.value),
      labelText: lit(look.labelText),
      legend: lit(look.legend),
      ...(crossed ? { series: [], slices: [] } : {}),
      frame: { ...look.frame, line: ruled(look.frame.line) },
    },
  };
}
