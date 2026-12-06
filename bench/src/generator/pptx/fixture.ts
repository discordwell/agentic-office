// What a generated deck declares beside its bytes: its spec, the count of every feature it holds, and each planted
// feature with where it sits, so a check reads each one back with the bench's reader. A slide is numbered from 1, as a
// person counts, and a piece is named by its slide and its name.

export const DECK_FAMILIES = [
  "briefing",
  "drift",
  "defects",
  "motion",
  "groups",
  "structure",
] as const;
export type DeckFamily = (typeof DECK_FAMILIES)[number];

export interface DeckSpec {
  readonly family: DeckFamily;
  readonly seed: number;
  /** Slides, for the briefing and drift families. */
  readonly slides?: number;
  /** Drift only: "sections" adds Section Header slides; "habit" sets every title's size by hand. */
  readonly variant?: "plain" | "sections" | "habit";
}

export const DECK_FEATURES = [
  "slides",
  "hidden_slides",
  "notes_slides",
  "sections",
  "custom_shows",
  "section_header_slides",
  "placeholders",
  "text_boxes",
  "shapes",
  "pictures",
  "tables",
  "charts",
  "groups",
  "group_members",
  "connectors",
  "paragraphs",
  "sub_points",
  "effects",
  "paragraph_builds",
  "transitions",
  "external_links",
  "slide_links",
  "media_parts",
  "embedded_workbooks",
  "color_map_overrides",
] as const;
export type DeckFeature = (typeof DECK_FEATURES)[number];

export type DepartureKind =
  | "look_differs"
  | "off_theme_color"
  | "place_differs"
  | "font_not_in_theme"
  | "title_in_text_box";

export interface Diff {
  readonly prop: "face" | "sizePt" | "color" | "place";
  readonly value: string;
  readonly classValue: string;
}

export type Planted =
  | {
      readonly kind: "departure";
      readonly departure: DepartureKind;
      readonly slide: number;
      readonly piece: string;
      /** From 0; null for the whole piece. */
      readonly paragraph: number | null;
      /** Each property it differs in, as the view prints it. */
      readonly diffs: readonly Diff[];
      /** title_in_text_box: the layout's title placeholder left empty. */
      readonly emptyTitle?: string;
    }
  | { readonly kind: "overflow"; readonly slide: number; readonly piece: string }
  | { readonly kind: "stale_shrink"; readonly slide: number; readonly piece: string }
  | {
      readonly kind: "overlap";
      readonly slide: number;
      /** Back to front. */
      readonly pieces: readonly [string, string];
    }
  | {
      readonly kind: "off_slide";
      readonly slide: number;
      readonly piece: string;
      readonly wholly: boolean;
    };

export interface DeckFixture {
  readonly spec: DeckSpec;
  readonly counts: Readonly<Partial<Record<DeckFeature, number>>>;
  readonly planted: readonly Planted[];
}
