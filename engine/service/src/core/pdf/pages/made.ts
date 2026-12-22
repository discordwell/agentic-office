// A new PDF made of other PDFs' pages: every page of each or those asked, in the order given, through the page list's
// writer with no file of its own. A file that does not read as a PDF, is encrypted or has not the pages asked is named
// and nothing is made.
import type { PagesFacts } from "@agentic-office/contracts";
import type { FileId, ListedPage, PageTurn } from "@agentic-office/types";
import { fitsKept } from "../notes/index.ts";
import { openObjects, type FormOwn } from "../objects/index.ts";
import { formOwnOf, pageTree } from "../read/index.ts";
import { pagesIn, type PageSpan } from "./asked.ts";
import type { PagesSource } from "./slots.ts";
import { writePages } from "./write.ts";

export type PdfMade =
  | {
      readonly ok: true;
      readonly bytes: Uint8Array;
      readonly facts: PagesFacts;
      /** Each source's page count and the pages of it taken, in the order given. */
      readonly taken: readonly { readonly count: number; readonly pages: readonly number[] }[];
    }
  | {
      readonly ok: false;
      readonly file: string;
      readonly why: "unreadable" | "encrypted" | "no_pages" | "not_in_it";
      readonly detail: string;
    };

/** A file to take pages of; `pages` null: every one. */
export interface PageGiver {
  readonly name: string;
  readonly bytes: Uint8Array;
  readonly pages: readonly PageSpan[] | null;
  readonly turn: PageTurn;
}

export async function pdfFrom(sources: readonly PageGiver[]): Promise<PdfMade> {
  const attached = new Map<FileId, PagesSource>();
  const pages: ListedPage[] = [];
  const taken: { count: number; pages: number[] }[] = [];
  for (const [i, s] of sources.entries()) {
    const opened = await openObjects(s.bytes);
    if (!opened.ok) {
      const { refusal } = opened;
      return refusal.reason === "encrypted"
        ? { ok: false, file: s.name, why: "encrypted", detail: refusal.case }
        : { ok: false, file: s.name, why: "unreadable", detail: refusal.detail };
    }
    if (opened.doc.encryption !== null)
      return { ok: false, file: s.name, why: "encrypted", detail: "encrypted" };
    const count = pageTree(opened.doc).length;
    if (count === 0) return { ok: false, file: s.name, why: "no_pages", detail: "" };
    const asked = pagesIn(s.pages ?? [{ from: 1, to: null }], count, s.name);
    if (typeof asked === "string") return { ok: false, file: s.name, why: "not_in_it", detail: asked };
    taken.push({ count, pages: asked });
    const file = `source:${i}` as FileId;
    attached.set(file, { name: s.name, doc: opened.doc, form: await formOwnOf(opened.doc, null) });
    for (const page of asked) pages.push({ file, page, turn: s.turn });
  }
  const r = writePages({ own: null, attached, pages });
  if (!r.ok) throw new Error(`the pages of ${sources.length} files did not write: ${r.refusal.why}`);
  return { ok: true, bytes: await fitted(r.bytes, r.form), facts: r.facts, taken };
}

/** `bytes` with each box a save of ours fitted a value in written as its form sets it, then as drawn. */
async function fitted(bytes: Uint8Array, form: FormOwn): Promise<Uint8Array> {
  if (form.flags.size === 0) return bytes;
  const opened = await openObjects(bytes);
  return opened.ok ? (await fitsKept(opened.doc, form)).bytes : bytes;
}

/** A file's page count, as a page list that brings its pages in reads it, or why it cannot give them. */
export async function pageCountOf(
  bytes: Uint8Array,
): Promise<{ readonly count: number } | "encrypted" | "unreadable"> {
  const opened = await openObjects(bytes);
  if (!opened.ok) return opened.refusal.reason === "encrypted" ? "encrypted" : "unreadable";
  if (opened.doc.encryption !== null) return "encrypted";
  const count = pageTree(opened.doc).length;
  return count === 0 ? "unreadable" : { count };
}
