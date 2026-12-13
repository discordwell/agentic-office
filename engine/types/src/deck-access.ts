// The deck ops an accessible or translated deck needs: a table's header row marked, and the file's own properties,
// whose language also becomes every run's proofing language; and a chart's look.
import type { ChartTextPart } from "./deck-compose.ts";
import type { AnchorId } from "./ids.ts";
import type { ChartStack } from "./sheet.ts";

/**
 * A chart's look, written in its own part as PowerPoint writes it: each part's text size in points, and each named
 * series' colour, a theme colour by its name or six hex digits; `axis`: where its value axis starts and ends, null
 * for an end the application sets.
 */
export interface ChartLookOp {
  readonly op: "chart_look";
  readonly anchor: AnchorId;
  readonly expect: string;
  readonly sizes: readonly { readonly part: ChartTextPart; readonly pt: number }[];
  readonly colours: readonly { readonly series: string; readonly colour: string }[];
  readonly axis?: { readonly min: number | null; readonly max: number | null };
  /** Its series stacked, a bar, column or area chart's; null: side by side. */
  readonly stack?: ChartStack | null;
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
 * The file's title, author and language in docProps/core.xml; the language also tags every run. `size`: the slides'
 * size in EMU, which the masters and layouts follow (deck-ops/look/slide-size.ts). `footer`: the words every slide
 * whose layout has a footer placeholder shows (deck-ops/look/footer.ts). Absent: as it is.
 */
export interface SetFile {
  readonly op: "set_file";
  readonly title?: string;
  readonly author?: string;
  readonly language?: string;
  readonly size?: { readonly cx: number; readonly cy: number };
  readonly footer?: string;
}
