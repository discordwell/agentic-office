// The deck ops an accessible or translated deck needs: a table's header row marked, and the file's own properties,
// whose language also becomes its words' proofing language; and a chart's look.
import type { ChartSizePart, NamedPlace } from "./deck-compose.ts";
import type { AnchorId } from "./ids.ts";
import type { ChartDress, NamedLabels, SeriesNamed } from "./chart-dress.ts";
import type { ChartLegendAt, ChartStack, ChartTickLabels } from "./sheet.ts";

/**
 * A chart's look, written in its own part as PowerPoint writes it: each part's text size in points, and each named
 * series' colour, a theme colour by its name or six hex digits; `axis`: where its value axis starts and ends, null
 * for an end the application sets.
 */
export interface ChartLookOp {
  readonly op: "chart_look";
  readonly anchor: AnchorId;
  readonly expect: string;
  readonly sizes: readonly { readonly part: ChartSizePart; readonly pt: number }[];
  readonly colours: readonly (SeriesNamed & { readonly colour: string })[];
  /** What a named series is drawn as among columns, lines and areas, and on which value axis. */
  readonly places?: readonly NamedPlace[];
  readonly axis?: { readonly min: number | null; readonly max: number | null };
  /** Its series stacked, a bar, column or area chart's; null: side by side. */
  readonly stack?: ChartStack | null;
  /** Where its legend stands; null: none. */
  readonly legend?: ChartLegendAt | null;
  /** Where the names of its categories stand. */
  readonly tickLabels?: ChartTickLabels;
  readonly dress?: ChartDress;
  /** Each named series' values written at its points, or taken off. */
  readonly labels?: readonly NamedLabels[];
  /** The colour of its words but those inside its bars and slices, a theme colour by its name or six hex digits. */
  readonly ink?: string;
}

/** A table's first row marked as the header row a screen reader announces with each cell, or unmarked. */
export interface MarkHeader {
  readonly op: "edit_table";
  /** The table, or any cell of it. */
  readonly anchor: AnchorId;
  readonly expect: string;
  readonly edit: "mark_header";
  readonly header: boolean;
}

/**
 * The file's title, author and language in docProps/core.xml; the language also tags the deck's words, but those marked
 * in a language other than its main one, unless `allWords`. `size`: the slides' size in EMU, which the masters and
 * layouts follow (deck-ops/look/slide-size.ts). `look`: the look of a deck made from the starter
 * (starters/look.ts). Absent: as it is.
 */
export interface SetFile {
  readonly op: "set_file";
  readonly title?: string;
  readonly author?: string;
  readonly language?: string;
  readonly allWords?: boolean;
  readonly size?: { readonly cx: number; readonly cy: number };
  readonly look?: DeckLook;
}

/** A main and a second colour, each a word or # and six hex digits, the title slide's graphic, and two faces. */
export interface DeckLook {
  readonly main: string;
  readonly second: string;
  readonly motif: string;
  readonly heading: string;
  readonly body: string;
  /** Theme slots whose colour was just set by itself, which a look written leaves as it is. */
  readonly keeps?: readonly string[];
}

/** Which slides show their number, in deck.md's words: all but title slides, none, or every slide. */
export const DECK_NUMBERS = ["on", "off", "on, title slides too"] as const;
export type DeckNumbers = (typeof DECK_NUMBERS)[number];

/**
 * The deck's footer and slide numbers through its own places (deck-ops/slides/footers.ts): the words every slide's
 * footer shows, and which slides show their number, each a field. Absent: as it is. `master`: a master's label;
 * absent: every master's slides.
 */
export interface SetFooters {
  readonly op: "set_footers";
  readonly footer?: string;
  readonly numbers?: DeckNumbers;
  readonly master?: string;
}
