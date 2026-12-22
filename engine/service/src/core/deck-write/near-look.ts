// The look a new text box takes when its size is named: that of the deck's words nearest that size, never the habit of
// all its text boxes, which on a deck of big figures is the figures' own. Text boxes of the size on its slide say it
// first, then the deck's text boxes and body text within a quarter of the size, then those within twice it, where two
// slides or more hold some and most of them agree. What none of them says is plain: the slide's text colour, regular,
// on the left, in the body font. A colour from a slide of another background that does not read on this one gives way to
// the slide's text colour.
import type { ClassLook, ColorValue, FontRef } from "@agentic-office/contracts";
import { faceRefOf, mostVoted, onOwnFill } from "../pieces/classes.ts";
import { valueKey, type Look } from "../pieces/looks.ts";
import { shownFace } from "../pieces/shown-face.ts";
import type { Member } from "../pieces/members.ts";
import { effectiveRun, masterOf, writtenColor, type SlideModel } from "../pml/index.ts";
import { backgroundOf, readsOnSlide, textOn } from "./shapes/paint.ts";
import { eastAsianOn } from "./east-asian-face.ts";
import type { DeckWork } from "./work.ts";

/** How far a size may be from the one asked, as a share of either, nearest first. */
const REACH: readonly number[] = [1.25, 2];
/** Words this near in points are of one size. */
const SAME_PT = 0.5;
/** Slides that must hold words of a size before the deck has a look at it. */
const LEAST_SLIDES = 2;

/** The look a new text box states, its colour as a file writes it; null: the presentation's text style gives it. */
export interface NearLook {
  readonly look: Omit<ClassLook, "color">;
  readonly color: ColorValue | null;
  /** The face of its East Asian letters; null: the theme's. */
  readonly eastAsia: string | null;
}

/** Whether a member's words show how the deck sets text: a free text box's with no fill, or a body's, not a number's. */
function shows(m: Member): boolean {
  const worded = m.para.runs.some((r) => r.kind === "text" && r.text.trim() !== "");
  if (!worded || m.cell !== null) return false;
  return m.role === "body" || (m.role === "text" && m.path.length === 1 && !onOwnFill(m));
}

/** The members whose look the box takes, and how many slides must hold them. */
function nearest(
  w: DeckWork,
  slide: SlideModel,
  pt: number,
): { readonly of: readonly Member[]; readonly least: number } {
  const sized = w.classes.members.flatMap((m) => {
    const size = w.classes.looks.get(m)?.sizePt;
    return size === undefined || m.slide.master !== slide.master || !shows(m) ? [] : [{ m, size }];
  });
  const beside = sized.filter(
    ({ m, size }) => m.slide === slide && m.role === "text" && Math.abs(size - pt) <= SAME_PT,
  );
  if (beside.length > 0) return { of: beside.map((x) => x.m), least: 1 };
  for (const reach of REACH) {
    const of = sized
      .filter(({ size }) => Math.max(size / pt, pt / size) <= reach)
      .map((x) => x.m);
    if (new Set(of.map((m) => m.slideIndex)).size >= LEAST_SLIDES) return { of, least: LEAST_SLIDES };
  }
  return { of: [], least: LEAST_SLIDES };
}

/** The colour most characters of a member show, as the file writes it. */
function colorOf(w: DeckWork, m: Member): ColorValue | null {
  const { deck } = w.state;
  const shown = w.classes.looks.get(m)?.color?.rgb;
  const run = m.para.runs.findIndex(
    (r, i) =>
      r.kind === "text" &&
      r.text.trim() !== "" &&
      effectiveRun(deck, m.slide, m.at, m.paragraph, i).color.rgb === shown,
  );
  return run < 0 ? null : writtenColor(deck, m.slide, m.at, m.paragraph, run);
}

/** What the presentation's text style names for a text box that states none: only that is left unsaid. */
function given(w: DeckWork, prop: "color" | "font"): string | null {
  const style = w.state.deck.defaultTextStyle;
  const v = style?.get(1)?.defRun?.[prop] ?? style?.get(0)?.defRun?.[prop];
  return v === undefined ? null : JSON.stringify(v);
}

const BODY_FONT: FontRef = { theme: "minor", script: "lt" };

/** The look a new text box of `pt` points on `slide` states. */
export function lookNear(w: DeckWork, slide: SlideModel, pt: number): NearLook {
  const { of, least } = nearest(w, slide, pt);
  const lookOf = (m: Member): Look => w.classes.looks.get(m) ?? {};
  const voted = <K extends "bold" | "italic" | "align" | "face">(prop: K): Look[K] | undefined => {
    const won = mostVoted(of, (m) => valueKey(prop, lookOf(m)), least);
    return won === null ? undefined : lookOf(won.member)[prop];
  };
  const [bold, italic, align, face] = [voted("bold"), voted("italic"), voted("align"), voted("face")];
  const master = masterOf(w.state.deck, slide);
  const shown = shownFace(w.state.deck, slide.master);
  const none: FontRef = shown === null ? BODY_FONT : { name: shown };
  const ref = face === undefined || master === null ? none : faceRefOf(face, master, "text");
  const inks = mostVoted(of, (m) => JSON.stringify(colorOf(w, m)), least);
  const ink = inks === null ? null : colorOf(w, inks.member);
  const text = textOn(w, slide, "none");
  const own: ColorValue = { slot: text === "none" ? "tx1" : (text.ref as "tx1"), mods: [] };
  const kept =
    inks !== null &&
    ink !== null &&
    (backgroundOf(w, inks.member.slide) === backgroundOf(w, slide) ||
      readsOnSlide(w, slide, ink, pt, bold === true));
  const color = kept ? ink : own;
  return {
    look: {
      ...(bold === true ? { bold } : {}),
      ...(italic === true ? { italic } : {}),
      ...(align === undefined || align === "l" ? {} : { align }),
      ...(JSON.stringify(ref) === given(w, "font") ? {} : { face: { ref, name: face ?? shown ?? "" } }),
    },
    color: JSON.stringify(color) === given(w, "color") ? null : color,
    eastAsia: eastAsianOn(w.state.deck, slide),
  };
}
