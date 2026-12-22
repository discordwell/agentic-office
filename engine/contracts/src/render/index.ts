// @agentic-office/contracts/render: the render service's types. The conversion's targets and answers, the page
// images the render check compares, and doc.render's output (output.ts).
export * from "./output.ts";
import type { RenderRefusal } from "./output.ts";

/**
 * A PDF the conversion is asked for. Each is one row of the service's render/targets.ts, which names the form it
 * sends and the mark its answer must carry. The deck's rows: its hidden slides drawn too, a notes page a slide, or both.
 */
export type ConvertTarget =
  | "pdf"
  | "pdf_tagged"
  | "pdf_ua1"
  | "pdf_a2b"
  | "pdf_hidden_slides"
  | "pdf_notes_pages"
  | "pdf_notes_pages_hidden_slides";

/** The OOXML formats the converter writes: what a legacy or OpenDocument file becomes before it opens. */
export type OoxmlFormat = "docx" | "xlsx" | "pptx";

export type ConvertResult =
  | { readonly ok: true; readonly target: ConvertTarget; readonly pdf: Uint8Array }
  | { readonly ok: false; readonly refusal: RenderRefusal };

export interface ConvertInput {
  readonly bytes: Uint8Array;
  /** The file's name. Only its extension is sent, which the converter picks its import filter by. */
  readonly name: string;
}

/** An office file to a PDF: the service's officeConverter over a ConvertTransport (service/src/render/convert.ts). */
export interface OfficeConverter {
  convert(input: ConvertInput, target: ConvertTarget, deadlineMs: number): Promise<ConvertResult>;
}

/** One drawn page. */
export interface PageImage {
  /** From 1. */
  readonly page: number;
  readonly png: Uint8Array;
  readonly width: number;
  readonly height: number;
  /** The page's text lines in reading order, from its chars. */
  readonly lines: readonly string[];
  /** Each line's foot as a share of the page's height, 0 at its top: how far down a page its text runs. */
  readonly feet?: readonly number[];
  /** Each line's top, as its foot. */
  readonly tops?: readonly number[];
}

/** What drew the pages, so that two drawings compare only when one engine made both. */
export interface RenderEngine {
  /** What converted the file ("office conversion"), or null for a PDF that skipped the conversion. */
  readonly image: string | null;
  /** The rasterizer and its version. */
  readonly rasterizer: string;
}

/** Some or all pages of one file. */
export interface RenderedPages {
  readonly pageCount: number;
  /** In page order. A caller that asked for some pages gets those. */
  readonly pages: readonly PageImage[];
  readonly engine: RenderEngine;
}

/** A text line that differs on a page, by its index there: null on the side that has no line at that index. */
export interface LineChange {
  readonly base: string | null;
  readonly draft: string | null;
}

export interface ChangedPage {
  readonly page: number;
  readonly lines: readonly LineChange[];
}

/** What comparePages found between a base's pages and a draft's. */
export interface PageDiff {
  /** Both counts, when they differ in every render compared; else null. */
  readonly pageCount: { readonly base: number; readonly draft: number } | null;
  /** The pages compared: those before the first edited page, or every page both sides drew. */
  readonly compared: readonly number[];
  /** The compared pages whose images differ in every render compared, less those the page-count rule explains. */
  readonly changed: readonly ChangedPage[];
  /**
   * False when one render of each side found a difference: the caller draws both sides again and compares the two
   * renders, and only what both show is kept.
   */
  readonly confirmed: boolean;
}
