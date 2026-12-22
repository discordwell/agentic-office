// What the main thread asks PDF.js's worker (pdfjs-worker.ts) of one file, and what it answers. Pages are 0-based.
import type { SecondLetters, SecondReader } from "@agentic-office/contracts";

export type SecondRead = Awaited<ReturnType<SecondReader["read"]>>;

export type PdfjsJob =
  | { readonly kind: "facts"; readonly pdf: Uint8Array }
  | { readonly kind: "letters"; readonly pdf: Uint8Array; readonly pages: readonly number[] };

export type PdfjsReply =
  | { readonly kind: "facts"; readonly read: SecondRead }
  | { readonly kind: "letters"; readonly pages: readonly SecondLetters[] };
