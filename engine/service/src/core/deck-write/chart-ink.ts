// The colour of a new chart's texts on the slide it stands on. On a dark slide its greys of the text colour would be
// dim or gone: its texts take the colour the slide's own text reads in. A look taken from a chart of the deck keeps
// its colours where they read on this slide; between two light slides it is taken as it is.
import type { AxisLook, TextLook } from "../charts/index.ts";
import { firstColor } from "../pml/color.ts";
import type { SlideModel } from "../pml/index.ts";
import { A } from "../pml/xml.ts";
import { tokenizeXml } from "../xml/tokenize.ts";
import type { LikeChart } from "./chart-like.ts";
import { onDark, readsOnSlide, textOn } from "./shapes/paint.ts";
import type { DeckWork } from "./work.ts";

/** The theme colour of the slide's text, as it reads on the slide's background. */
function inkOf(w: DeckWork, slide: SlideModel): string {
  const ink = textOn(w, slide, "none");
  return ink === "none" ? "tx1" : ink.ref;
}

/** The theme colour a dark slide's text reads in; null for a slide that is not dark. */
export const darkInk = (w: DeckWork, slide: SlideModel): string | null =>
  onDark(w, slide) ? inkOf(w, slide) : null;

/** A chart's look for a new one on `slide`: each text that would not read there, on or from a dark slide, in its ink. */
export function readable(w: DeckWork, slide: SlideModel, like: LikeChart): LikeChart {
  const from = w.state.deck.slides[like.slide - 1];
  if (!onDark(w, slide) && (from === undefined || !onDark(w, from))) return like;
  const reads = (l: TextLook, bold: boolean): boolean => {
    const colour = l.colour ?? `<a:schemeClr val="tx1"/>`;
    const r = tokenizeXml(`<a:solidFill xmlns:a="${A}">${colour}</a:solidFill>`);
    const c = r.ok ? firstColor(r.tokens, r.tokens.root) : null;
    return c === null || readsOnSlide(w, slide, c, l.sz / 100, bold);
  };
  const lit = <T extends TextLook>(l: T, bold = false): T =>
    reads(l, bold) ? l : { ...l, colour: `<a:schemeClr val="${inkOf(w, slide)}"/>` };
  const axis = (a: AxisLook | null): AxisLook | null =>
    a === null || a.text === null ? a : { ...a, text: lit(a.text) };
  const { title, category, value, labelText, legend } = like.look;
  return {
    ...like,
    look: {
      ...like.look,
      title: title === null ? null : lit(title, title.bold),
      category: axis(category),
      value: axis(value),
      labelText: lit(labelText),
      legend: lit(legend),
    },
  };
}
