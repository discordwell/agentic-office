// The inks a note of ours is drawn in, one set for every kind, so its colour says what it finds: a printed note's
// text, a mark on words, a sticky note's icon. Apart from the drawing code, so the read tells a note's ink by its
// colour (read/notes.ts).
import { NOTE_INKS, type NoteInk, type NoteMark } from "@agentic-office/types";
import { YELLOW } from "./icons.ts";

/** What takes a colour of its own: the two marks, and a sticky note's icon. */
export type Marked = NoteMark | "icon";

/** A highlighter's yellow, a blue for an underline that reads apart from the page's black text, a note's yellow. */
const OWN: Readonly<Record<Marked, readonly number[]>> = {
  highlight: [1, 0.92, 0.23],
  underline: [0.1, 0.35, 0.85],
  icon: YELLOW,
};
/**
 * Each ink as printed text and an underline take it: dark enough for small text on white paper, in colour or grey, a
 * contrast of at least 4.5 to 1 (WCAG's for body text).
 */
const DARK: Readonly<Record<NoteInk, readonly number[]>> = {
  red: [0.8, 0, 0],
  blue: [0, 0.2, 0.7],
  green: [0, 0.45, 0.15],
  purple: [0.45, 0.1, 0.6],
  orange: [0.7, 0.3, 0],
};
/** Each ink as a highlight or an icon fills with it: a light tint, so the words under it or an icon's lines stay dark. */
const TINT: Readonly<Record<NoteInk, readonly number[]>> = {
  red: [1, 0.6, 0.6],
  blue: [0.62, 0.8, 1],
  green: [0.6, 0.9, 0.6],
  purple: [0.85, 0.68, 1],
  orange: [1, 0.76, 0.42],
};

/** A mark's or an icon's colour in `ink`, or its kind's own with none. */
export function markColour(kind: Marked, ink: NoteInk | null | undefined): readonly number[] {
  if (ink === null || ink === undefined) return OWN[kind];
  return kind === "underline" ? DARK[ink] : TINT[ink];
}

/** The ink a mark's or an icon's colour /C is, within a hundredth; null for its kind's own or any other colour. */
export function inkOfColour(kind: Marked, c: readonly number[]): NoteInk | null {
  const near = (x: readonly number[]): boolean =>
    x.length === c.length && x.every((v, k) => Math.abs(v - (c[k] ?? -1)) < 0.01);
  return NOTE_INKS.find((ink) => near(markColour(kind, ink))) ?? null;
}

/** A printed text's fill operator in an ink, as a /DA and its drawing set it. */
export const inkFill = (ink: NoteInk): string => `${DARK[ink].join(" ")} rg`;

/** The ink a printed note beside what it marks takes when its line names none: a pen's blue, which warns of nothing. */
export const PLAIN_INK: NoteInk = "blue";

/** The ink of a printed note of ours, read from the colour its /DA sets; null when it sets none of them. */
export const inkOfDa = (da: string): NoteInk | null =>
  NOTE_INKS.find((ink) => da.trimEnd().endsWith(inkFill(ink))) ?? null;
