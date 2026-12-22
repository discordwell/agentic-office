// Words typed on a PDF's pages as text boxes (FreeText annotations), the usual way to fill in a form with no fields: they
// show as words of the page, so they are words of the Word file, where each stands (placing.ts). A callout, whose line
// points at what it speaks of, is a remark on the page and stays one of the notes the receipt names.
import type { NoteModel } from "@agentic-office/contracts";
import type { PdfModel } from "../../core/pdf/read/index.ts";
import type { OnPage } from "./count.ts";
import { put, type PageEdit } from "./placing.ts";

/** About how wide a typed letter is, in points: a box is often drawn wider than its words. */
const LETTER = 6;
/** One sign typed to tick a box. */
const MARK = /^[xX\u2022\u25cf\u2611-\u2612\u2713-\u2718]$/u;

/** The text boxes put into the pages, and those that could not be, each by its words. */
export interface TypedOn {
  readonly words: readonly OnPage[];
  readonly unplaced: readonly OnPage[];
}

const typed = (n: NoteModel): boolean =>
  n.kind === "free_text" && !n.hidden && n.callout !== true && n.replyTo === null && (n.text ?? "").trim() !== "";

/** A PDF's model with the words typed on its pages among the pages' own, and its other notes. */
export function withTextBoxes(model: PdfModel): { readonly model: PdfModel; readonly boxes: TypedOn } {
  const boxes = model.notes.filter(typed);
  if (boxes.length === 0) return { model, boxes: { words: [], unplaced: [] } };
  const edits = model.pages.map((p): PageEdit => ({ lines: [...p.lines], blocks: [...p.blocks] }));
  const [words, unplaced]: [OnPage[], OnPage[]] = [[], []];
  for (const n of [...boxes].sort((a, b) => a.rect.top - b.rect.top || a.rect.x0 - b.rect.x0)) {
    const k = model.pages.findIndex((p) => p.key === n.page);
    const [page, edit] = [model.pages[k], edits[k]];
    const text = (n.text ?? "").trim();
    const wide = LETTER * Math.max(...text.split(/[\r\n]+/u).map((l) => l.length)) + 4;
    const rect = { ...n.rect, x1: Math.min(n.rect.x1, n.rect.x0 + wide) };
    const placed =
      page !== undefined && edit !== undefined && page.text !== "scanned" &&
      put(edit, { rect, tick: MARK.test(text), loose: true }, text, new Set());
    (placed ? words : unplaced).push({ page: k + 1, text });
  }
  const pages = model.pages.map((p, k) => ({ ...p, ...edits[k] }));
  return { model: { ...model, pages, notes: model.notes.filter((n) => !typed(n)) }, boxes: { words, unplaced } };
}
