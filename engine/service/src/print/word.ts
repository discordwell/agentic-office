// A Word file drawn as PDF pages, as it prints: LibreOffice draws a copy set to show its tracked changes accepted
// (word-look.ts's clean look), or marked when asked `with changes`. Neither draws a comment's balloon: LibreOffice
// 24.2's export of comments in the margin fails, and its comments as PDF notes are notes poppler calls malformed.
// The receipt says how many changes and comments the file holds.
import type { OfficeConverter } from "@agentic-office/contracts/render";
import type { PrintSettings } from "@agentic-office/types";
import { reviewCount, type ReviewCount } from "../ao/track.ts";
import { converted, type Drew } from "./convert.ts";
import { wordLook } from "./word-look.ts";

export interface WordDrawn {
  readonly kind: "word";
  readonly withChanges: boolean;
  /** The file's tracked changes and comments; null when they cannot be counted. */
  readonly review: ReviewCount | null;
}

export async function drawWord(
  source: { readonly name: string; readonly bytes: Uint8Array },
  settings: PrintSettings & { readonly kind: "word" },
  converter: OfficeConverter,
  deadlineMs: number,
): Promise<Drew<WordDrawn>> {
  const copy = wordLook(source.bytes, settings.withChanges ? "markup" : "clean");
  if (typeof copy === "string") return { ok: false, why: "unreadable", detail: copy };
  const pdf = await converted(converter, { name: source.name, bytes: copy }, "pdf", deadlineMs);
  if (!pdf.ok) return pdf;
  const facts = { kind: "word" as const, withChanges: settings.withChanges, review: reviewCount(source.bytes) };
  return { ok: true, pdf: pdf.pdf, facts };
}
