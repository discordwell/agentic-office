// doc.render's output: the pages of the current draft as text facts, the layout notes computed from the drawn pages,
// and which page images came with the result. A note is a fact with numbers, never a judgement; a note that cannot be
// made exact is not made (engine/service/src/render/).
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";

/**
 * Why a conversion gave no PDF. `deadline`: no answer before the caller's deadline. `load_failed`: the converter
 * could not load the file. `bad_answer`: an answer that is not a PDF, or a status no row maps. `unsupported_target`:
 * the PDF lacks the target's mark, or the converter refused the target's form; a plain PDF never stands in for it.
 * `unreachable`: the transport reached no converter.
 */
export type RenderRefusalCode =
  | "deadline"
  | "load_failed"
  | "bad_answer"
  | "unsupported_target"
  | "unreachable";

export interface RenderRefusal {
  readonly code: RenderRefusalCode;
  /** For the person who reads the log: the status, sizes and marks, never the file's name or content. */
  readonly detail: string;
}

/** What a layout note states. */
export const LAYOUT_NOTE_KINDS = [
  "page_count",
  "short_last_page",
  "heading_at_page_end",
  "caption_at_page_end",
  "lead_not_kept",
  "past_text_area",
  "past_page_edge",
  "row_split",
  "table_split",
  "tight_after_table",
  "cut_from_table",
  "empty_last",
  "empty_before_break",
  "moved_whole",
  "text_outside_box",
  "text_overlap",
  "empty_lower_part",
  "sheet_pages",
  "hash_cells",
  "empty_chart",
  "small_scale",
  "chart_split",
  "stray_row",
  "stray_column",
  "touching_text",
] as const;
export type LayoutNoteKind = (typeof LAYOUT_NOTE_KINDS)[number];

export interface LayoutNote {
  readonly kind: LayoutNoteKind;
  /** The page it is about; null for the whole file. */
  readonly page: number | null;
  /** One line. */
  readonly text: string;
  /** Whether the turn's edits made it: new this turn, or there in the version the turn opened. Absent where that
   * version was not drawn, the file is new this turn, or the note is the count or a sheet's pages. */
  readonly turn?: "new" | "before";
}

/** One page as the legend gives it: its first and last line of text, and the anchors of the blocks that start on it. */
export interface PageLegend {
  readonly page: number;
  readonly first: string | null;
  readonly last: string | null;
  readonly starts: readonly string[];
  /** The deck's slide this page draws: its number in the deck, hidden slides counted, and whether a slide show hides
   * it. null for a page of another format, or of a deck whose pages match no list of its slides. */
  readonly slide: { readonly number: number; readonly hidden: boolean } | null;
}

export interface DrawnImage {
  readonly page: number;
  readonly width: number;
  readonly height: number;
}

export interface RenderOutput {
  readonly doc: string;
  readonly draft: number;
  /** A deck's pages are its slides. */
  readonly unit: "page" | "slide";
  readonly pageCount: number;
  /** The count of the version the turn opened; null for a file made this turn, or one not drawn. */
  readonly before: number | null;
  readonly legend: readonly PageLegend[];
  /** Pages the legend leaves out past its cap, when no page was asked. */
  readonly unlisted: number;
  readonly notes: readonly LayoutNote[];
  /** The images with the result, in page order. Their bytes ride beside the text, never in the output. */
  readonly images: readonly DrawnImage[];
  /** "text_only": the surface carries no image, so none was drawn. */
  readonly noImages: "text_only" | null;
  readonly failed: RenderRefusal | null;
}

/** What a doc.render call asks of the session besides its input: whether the surface carries images. */
export interface RenderAsk {
  readonly images: boolean;
}

/** What the session gives the handler: the output, and the PNG of each image it lists. */
export interface RenderDrawn {
  readonly output: RenderOutput;
  readonly pngs: readonly { readonly page: number; readonly png: Uint8Array }[];
}

const RefusalCodeSchema = z.enum([
  "deadline",
  "load_failed",
  "bad_answer",
  "unsupported_target",
  "unreachable",
]);
const count = z.number().int().nonnegative();
export const RenderOutputSchema: Schema<RenderOutput> = z.strictObject({
  doc: z.string(),
  draft: count,
  unit: z.enum(["page", "slide"]),
  pageCount: count,
  before: z.nullable(count),
  legend: z.array(
    z.strictObject({
      page: count,
      first: z.nullable(z.string()),
      last: z.nullable(z.string()),
      starts: z.array(z.string()),
      slide: z.nullable(z.strictObject({ number: count, hidden: z.boolean() })),
    }),
  ),
  unlisted: count,
  notes: z.array(
    z.strictObject({
      kind: z.enum(LAYOUT_NOTE_KINDS),
      page: z.nullable(count),
      text: z.string(),
      turn: z.exactOptional(z.enum(["new", "before"])),
    }),
  ),
  images: z.array(z.strictObject({ page: count, width: count, height: count })),
  noImages: z.nullable(z.literal("text_only")),
  failed: z.nullable(z.strictObject({ code: RefusalCodeSchema, detail: z.string() })),
});
