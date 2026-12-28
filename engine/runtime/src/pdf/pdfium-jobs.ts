// What the main thread asks PDFium's worker (pdfium-worker.ts) and what it answers. Pages are 0-based, as PDFium
// counts them. An open document lives in the worker under the id its open gave it; a worker started again after a
// deadline or a crash holds none, and answers `gone` so the caller opens the document again.
import type { EngineDoc, LentFace, LetterUnder, PageLines, ShownPage, Undrawn } from "@agentic-office/contracts";
import type { Rect } from "@agentic-office/types";

/** The deck renderer's job: pages drawn inside a pixel box, keeping their shape. */
export interface DrawJob {
  readonly pdf: Uint8Array;
  /** Page indexes from 0. */
  readonly pages: readonly number[];
  readonly maxWidth: number;
  readonly maxHeight: number;
}
export type DrawReply =
  | {
      readonly ok: true;
      readonly pages: readonly {
        readonly page: number;
        readonly png: Uint8Array;
        readonly width: number;
        readonly height: number;
        /** The base names of the fonts the page draws with, subset tags kept. */
        readonly fonts: readonly string[];
      }[];
    }
  | { readonly ok: false; readonly detail: string };

export type CharsAnswer = Awaited<ReturnType<EngineDoc["chars"]>>;
export type ObjectsAnswer = Awaited<ReturnType<EngineDoc["objects"]>>;
export type FieldsAnswer = Awaited<ReturnType<EngineDoc["formFields"]>>;
export type AnnotsAnswer = Awaited<ReturnType<EngineDoc["annots"]>>;

/** All a page's reader asks of one page. */
export interface PageAnswer {
  readonly chars: CharsAnswer;
  readonly objects: ObjectsAnswer;
}

export type PdfiumJob =
  | ({ readonly kind: "draw" } & DrawJob)
  | { readonly kind: "open"; readonly id: number; readonly pdf: Uint8Array }
  /** The file written again without its lock, where it opens with no password; the worker keeps nothing of it. */
  | { readonly kind: "unlock"; readonly pdf: Uint8Array }
  /** Typefaces to draw with where a file has none of its own; every document is let go of, as it holds the fonts it was drawn with. */
  | { readonly kind: "lend"; readonly faces: readonly LentFace[] }
  | { readonly kind: "chars" | "objects" | "annots" | "undrawn"; readonly id: number; readonly page: number }
  | { readonly kind: "lined"; readonly id: number; readonly page: number; readonly shown: ShownPage }
  /** The characters and objects of `pages` in their order, as many as are read in a short while and one at least. */
  | { readonly kind: "pages"; readonly id: number; readonly pages: readonly number[] }
  | { readonly kind: "fields"; readonly id: number; readonly pages?: readonly number[] }
  | {
      readonly kind: "render";
      readonly id: number;
      readonly page: number;
      readonly longSidePx: number;
      readonly clip: Rect | null;
      readonly withForms: boolean;
      readonly bare: boolean;
      readonly loose: boolean;
    }
  | { readonly kind: "still_shown"; readonly id: number; readonly page: number; readonly letters: readonly LetterUnder[] }
  | { readonly kind: "close"; readonly id: number }
  /** The names of the functions the WebAssembly build exports, for pdfium_calls. */
  | { readonly kind: "exports" };

export type PdfiumReply =
  | { readonly kind: "drawn"; readonly reply: DrawReply }
  | { readonly kind: "opened"; readonly pageCount: number }
  | { readonly kind: "refused"; readonly error: number }
  | { readonly kind: "unlocked"; readonly pdf: Uint8Array | null }
  | { readonly kind: "gone" }
  | { readonly kind: "chars"; readonly chars: CharsAnswer }
  | { readonly kind: "lined"; readonly lines: PageLines }
  | { readonly kind: "objects"; readonly objects: ObjectsAnswer }
  | { readonly kind: "pages"; readonly pages: readonly PageAnswer[] }
  | { readonly kind: "annots"; readonly annots: AnnotsAnswer }
  | { readonly kind: "fields"; readonly fields: FieldsAnswer }
  | { readonly kind: "png"; readonly png: Uint8Array }
  | { readonly kind: "shares"; readonly shares: readonly (number | null)[] }
  | { readonly kind: "undrawn"; readonly letters: readonly Undrawn[] }
  | { readonly kind: "lent" }
  | { readonly kind: "closed" }
  | { readonly kind: "exports"; readonly names: readonly string[] }
  | { readonly kind: "no_page"; readonly page: number; readonly pageCount: number };
