// A deck drawn as PDF pages: LibreOffice draws the slides one a page at the slide's size, or a notes page a slide (its
// own notes-page export), with its hidden slides left out unless asked; a handout is then ao's own placing of those
// slide pages (core/pdf/handout). The deck's slides, which are hidden and its language come from ao's reader.
import type { OpenDocument } from "@agentic-office/contracts";
import type { ConvertTarget, OfficeConverter } from "@agentic-office/contracts/render";
import type { DeckPages, HandoutPaper, PrintSettings } from "@agentic-office/types";
import { DEFAULT_LIMITS, openPackage, packageParts, partBytes } from "../core/opc/index.ts";
import { coreProps } from "../core/pml/core-props.ts";
import { readDeck } from "../core/pml/index.ts";
import { writeHandout } from "../core/pdf/handout/index.ts";
import { openObjects } from "../core/pdf/objects/index.ts";
import { pageTree } from "../core/pdf/read/index.ts";
import { converted, type Drew } from "./convert.ts";

export interface DeckDrawn {
  readonly kind: "deck";
  readonly pages: DeckPages;
  /** The deck's slide count. */
  readonly slides: number;
  /** Each hidden slide's number. */
  readonly hidden: readonly number[];
  /** The number of each slide drawn, in order. */
  readonly numbers: readonly number[];
  readonly hiddenDrawn: boolean;
  /** A handout's paper: as asked, else by the deck's language. */
  readonly paper: HandoutPaper | null;
  /** The deck's language, which a handout's paper goes by when none is asked. */
  readonly language: string | null;
  /** A handout's ruled lines: how many by each slide, and where. */
  readonly rules: { readonly each: number; readonly at: "beside" | "under" } | null;
}

/** Letter for a US or Canadian language, else A4. */
export const paperFor = (language: string | null): HandoutPaper =>
  language !== null && /-(?:US|CA)$/iu.test(language) ? "Letter" : "A4";

/** The deck's language: its properties', else the one its text is most often marked in. */
function languageOf(doc: OpenDocument): string | null {
  const own = coreProps(doc)?.language ?? null;
  if (own !== null) return own;
  const counts = new Map<string, number>();
  for (const part of packageParts(doc)) {
    if (!/\/slides\/slide\d+\.xml$/iu.test(part.name)) continue;
    const bytes = partBytes(doc, part.name);
    if (bytes === undefined || !bytes.ok) continue;
    for (const m of new TextDecoder().decode(bytes.bytes).matchAll(/\blang="([A-Za-z-]+)"/gu))
      counts.set(m[1] ?? "", (counts.get(m[1] ?? "") ?? 0) + 1);
  }
  return [...counts].sort((a, b) => b[1] - a[1])[0]?.[0] ?? null;
}

const targetOf = (pages: DeckPages, hidden: boolean): ConvertTarget =>
  pages.as === "notes"
    ? hidden
      ? "pdf_notes_pages_hidden_slides"
      : "pdf_notes_pages"
    : hidden
      ? "pdf_hidden_slides"
      : "pdf";

export async function drawDeck(
  source: { readonly name: string; readonly bytes: Uint8Array },
  settings: PrintSettings & { readonly kind: "deck" },
  converter: OfficeConverter,
  deadlineMs: number,
): Promise<Drew<DeckDrawn>> {
  const opened = openPackage(source.bytes, DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? readDeck(opened.doc) : null;
  if (!opened.ok || read === null || !read.ok)
    return { ok: false, why: "unreadable", detail: "it does not open as a deck" };
  const slides = read.model.slides;
  const hidden = slides.flatMap((s, i) => (s.hidden ? [i + 1] : []));
  const numbers = slides.flatMap((s, i) => (s.hidden && !settings.hidden ? [] : [i + 1]));
  if (numbers.length === 0) return { ok: false, why: "no_pages", detail: "every slide is hidden" };
  const pdf = await converted(converter, source, targetOf(settings.pages, settings.hidden), deadlineMs);
  if (!pdf.ok) return pdf;
  const language = languageOf(opened.doc);
  const base = {
    kind: "deck" as const,
    slides: slides.length,
    hidden,
    hiddenDrawn: settings.hidden,
    numbers,
    language,
  };
  const p = settings.pages;
  if (p.as !== "handout")
    return { ok: true, pdf: pdf.pdf, facts: { ...base, pages: p, paper: null, rules: null } };
  const doc = await openObjects(pdf.pdf);
  if (!doc.ok) return { ok: false, why: "unreadable", detail: "LibreOffice's drawing does not read as a PDF" };
  const drawn = pageTree(doc.doc).length;
  const paper = p.paper ?? paperFor(language);
  const mine = drawn === numbers.length ? numbers : Array.from({ length: drawn }, (_, i) => i + 1);
  const handout = writeHandout(doc.doc, mine, { perPage: p.perPage, lines: p.lines, paper });
  if (handout === null)
    return { ok: false, why: "unreadable", detail: "a slide page of LibreOffice's drawing does not decode" };
  const at = handout.layout.rulesAt;
  return {
    ok: true,
    pdf: handout.bytes,
    facts: {
      ...base,
      pages: p,
      paper,
      rules: at === null ? null : { each: handout.layout.rulesEach, at },
    },
  };
}
