// The deck starter's themes: four looks a model picks by name, each a palette, a heading face, the treatment of its
// cover and section slides, and the mark beside a content slide's title. Every face is a pack 1 face, so every fit on
// a new deck is measured.
import { DECK_THEMES, type DeckTheme } from "@agentic-office/contracts";
import type { Motif } from "./cover-art.ts";

export { DECK_THEMES, type DeckTheme };

/**
 * How a cover and a section slide are drawn. field: the whole slide in the dark colour, a short rule above the title.
 * split: the top of the slide dark with the title at its foot, a strip, the subtitle on white below. band: white with
 * the title above a broad colour band that holds the subtitle. plain: white, a thick rule beside the title.
 */
export type CoverTreatment = "field" | "split" | "band" | "plain";
/** What marks a content slide's title: a short rule above it, a bar along the top edge, a bar beside it, a rule under it. */
export type TitleMark = "rule" | "topbar" | "sidebar" | "underline";
/** The pack 1 faces a heading may take. Text is always Calibri. */
export type HeadingFace = "Cambria" | "Calibri" | "Arial";

export interface DeckThemeSpec {
  readonly key: DeckTheme;
  /** The theme part's name, which a read prints. */
  readonly name: string;
  readonly colors: readonly (readonly [string, string])[];
  readonly heading: HeadingFace;
  readonly bold: boolean;
  readonly cover: CoverTreatment;
  /** The graphic beside the cover's words. */
  readonly motif: Motif;
  readonly mark: TitleMark;
}

export const BODY_FACE = "Calibri";
/** Every starter theme's name starts with it, so a read knows a deck began as a starter. */
export const STARTER_PREFIX = "Agentic Office";

/** A master whose theme is a starter's, so its layouts are the starter's. */
export const isStarter = (m: { readonly theme: { readonly name: string } }): boolean =>
  m.theme.name.startsWith(`${STARTER_PREFIX} `);

const palette = (
  dk1: string,
  dk2: string,
  lt2: string,
  accents: readonly [string, string, string, string, string, string],
): readonly (readonly [string, string])[] => [
  ["dk1", dk1],
  ["lt1", "FFFFFF"],
  ["dk2", dk2],
  ["lt2", lt2],
  ...accents.map((rgb, i) => [`accent${i + 1}`, rgb] as const),
  ["hlink", accents[0]],
  ["folHlink", accents[4]],
];

export const THEMES: Readonly<Record<DeckTheme, DeckThemeSpec>> = {
  slate: {
    key: "slate",
    name: `${STARTER_PREFIX} Slate`,
    colors: palette("1C2430", "14304A", "EAF0F5", [
      "1F5C8A",
      "E08A2E",
      "2E8C7E",
      "7A5BA6",
      "C0504D",
      "6B7A89",
    ]),
    heading: "Cambria",
    bold: true,
    cover: "field",
    motif: "tiles",
    mark: "rule",
  },
  harbor: {
    key: "harbor",
    name: `${STARTER_PREFIX} Harbor`,
    colors: palette("1B2626", "0E3B3A", "E6F1EF", [
      "13706A",
      "E86F4C",
      "E3A21A",
      "3A6EA5",
      "8C5E9E",
      "5E7B79",
    ]),
    heading: "Calibri",
    bold: true,
    cover: "split",
    motif: "tiles",
    mark: "topbar",
  },
  ember: {
    key: "ember",
    name: `${STARTER_PREFIX} Ember`,
    colors: palette("262222", "3A2E2A", "F5EEE8", [
      "A63D2A",
      "2F6F8F",
      "C98F1E",
      "5C8A4E",
      "7D5A8C",
      "8C7B70",
    ]),
    heading: "Arial",
    bold: true,
    cover: "band",
    motif: "tiles",
    mark: "sidebar",
  },
  ink: {
    key: "ink",
    name: `${STARTER_PREFIX} Ink`,
    colors: palette("111111", "111827", "F1F3F5", [
      "2B59C3",
      "E4572E",
      "17A398",
      "D99A00",
      "6C4AB6",
      "6B7280",
    ]),
    heading: "Calibri",
    bold: false,
    cover: "plain",
    motif: "tiles",
    mark: "underline",
  },
};

export const DEFAULT_THEME: DeckTheme = DECK_THEMES[0];
