// A Word file drawn as PDF pages, as it prints: LibreOffice draws a copy set to show its tracked changes accepted
// (word-look.ts's clean look), or marked when asked `with changes`. Neither draws a comment's balloon: LibreOffice
// 24.2's export of comments in the margin fails, and its comments as PDF notes are notes poppler calls malformed.
// The receipt says how many changes and comments the file holds.
import type { PrintSettings } from "@agentic-office/types";
import { DEFAULT_LIMITS, openPackage } from "../core/opc/index.ts";
import { reviewCount, type ReviewCount } from "../ao/track.ts";
import { converted, type Drew } from "./convert.ts";
import type { DrawFont } from "../core/pdf/fill/fonts.ts";
import { faceSwaps, facesOff, type FaceOff, type FaceSwap } from "./fonts.ts";
import type { Lacking } from "./held.ts";
import { readPages } from "./pages-read.ts";
import type { DrawTools } from "./tools.ts";
import { equationsPrinted, wordFaces, wordLacks } from "./word-words.ts";
import { wordLook } from "./word-look.ts";

export interface WordDrawn {
  readonly kind: "word";
  readonly withChanges: boolean;
  /** The file's tracked changes and comments; null when they cannot be counted. */
  readonly review: ReviewCount | null;
  /** The paragraphs and notes with words the drawing lacks. */
  readonly lacks: readonly Lacking[];
  readonly faces: readonly FaceSwap[];
  /** How many equations the file prints, which a LibreOffice with no Math part leaves blank. */
  readonly equations: number;
}

export async function drawWord(
  source: { readonly name: string; readonly bytes: Uint8Array },
  settings: PrintSettings & { readonly kind: "word" },
  tools: DrawTools,
): Promise<Drew<WordDrawn>> {
  const copy = wordLook(source.bytes, settings.withChanges ? "markup" : "clean");
  if (typeof copy === "string") return { ok: false, why: "unreadable", detail: copy };
  const pdf = await converted(tools.converter, { name: source.name, bytes: copy }, "pdf", tools.left());
  if (!pdf.ok) return pdf;
  const opened = openPackage(source.bytes, DEFAULT_LIMITS, ["wordprocessing"]);
  const pages = await readPages(pdf.pdf, tools.engine);
  const facts = {
    kind: "word" as const,
    withChanges: settings.withChanges,
    review: reviewCount(source.bytes),
    lacks: opened.ok && pages !== null ? wordLacks(opened.doc, pages) : [],
    faces: opened.ok && pages !== null ? faceSwaps(wordFaces(opened.doc), pages) : [],
    equations: opened.ok ? equationsPrinted(opened.doc) : 0,
  };
  return { ok: true, pdf: pdf.pdf, facts };
}

/** How many equations a Word file prints; none of a file that does not open. */
export function wordEquations(bytes: Uint8Array): number {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["wordprocessing"]);
  return opened.ok ? equationsPrinted(opened.doc) : 0;
}

/**
 * The faces of a Word file's words that a drawing of it, by the fonts it holds, set in other widths; none of a file that
 * does not open. The words are counted before there is a drawing.
 */
export function wordFacesOff(bytes: Uint8Array): (fonts: readonly DrawFont[]) => FaceOff[] {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["wordprocessing"]);
  return opened.ok ? facesOff(wordFaces(opened.doc)) : () => [];
}
