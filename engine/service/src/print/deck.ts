// A deck drawn as PDF pages: LibreOffice draws the slides one a page at the slide's size, or a notes page a slide
// (notes.ts), with its hidden slides left out unless asked; a handout is then ao's own placing of those slide pages
// (core/pdf/handout). The deck's slides, which are hidden and its language come from ao's reader, and what it holds
// that the drawing lacks from deck-words.ts.
import type { OpenDocument } from "@agentic-office/contracts";
import type { ConvertTarget } from "@agentic-office/contracts/render";
import type { DeckPages, HandoutPaper, PrintSettings } from "@agentic-office/types";
import { DEFAULT_LIMITS, openPackage, packageParts, partBytes, savePackage } from "../core/opc/index.ts";
import { coreProps } from "../core/pml/core-props.ts";
import { readDeck, type DeckModel } from "../core/pml/index.ts";
import { writeHandout } from "../core/pdf/handout/index.ts";
import { openObjects } from "../core/pdf/objects/index.ts";
import { pageTree } from "../core/pdf/read/index.ts";
import { drawnDeck } from "../render/deck-copy.ts";
import { converted, type Drew, type DrawRefused } from "./convert.ts";
import { deckFaces, deckLacks } from "./deck-words.ts";
import { faceSwaps, type FaceSwap } from "./fonts.ts";
import type { Lacking } from "./held.ts";
import { drawNotes, type NotesDrawn } from "./notes.ts";
import { readPages } from "./pages-read.ts";
import type { DrawTools } from "./tools.ts";

export interface DeckDrawn {
  readonly kind: "deck";
  readonly pages: DeckPages;
  /** The deck's slide count. */
  readonly slides: number;
  /** Each hidden slide's number. */
  readonly hidden: readonly number[];
  /** The number of each slide drawn, in order; on notes pages one a page, a slide whose notes go on more than once. */
  readonly numbers: readonly number[];
  /** Each slide whose notes are drawn smaller to fit under it, and the size of their smallest words in points. */
  readonly smaller: NotesDrawn["smaller"];
  readonly hiddenDrawn: boolean;
  /** A handout's paper: as asked, else by the deck's language. */
  readonly paper: HandoutPaper | null;
  /** The deck's language, which a handout's paper goes by when none is asked. */
  readonly language: string | null;
  /** A handout's ruled lines: how many by each slide, and where. */
  readonly rules: { readonly each: number; readonly at: "beside" | "under" } | null;
  /** The slides and notes with words the drawing lacks. */
  readonly lacks: readonly Lacking[];
  readonly faces: readonly FaceSwap[];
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

/** The slides one a page, or a notes page a slide with every word of its notes. */
async function pagesOf(
  source: { readonly name: string; readonly bytes: Uint8Array },
  doc: OpenDocument,
  deck: DeckModel,
  numbers: readonly number[],
  settings: PrintSettings & { readonly kind: "deck" },
  tools: DrawTools,
): Promise<(NotesDrawn & { readonly ok: true }) | DrawRefused> {
  const target = targetOf(settings.pages, settings.hidden);
  if (settings.pages.as === "notes") return drawNotes({ name: source.name, doc, deck, numbers, target }, tools);
  const pdf = await converted(tools.converter, source, target, tools.left());
  if (!pdf.ok) return pdf;
  return { ok: true, pdf: pdf.pdf, numbers, pages: await readPages(pdf.pdf, tools.engine), smaller: [] };
}

export async function drawDeck(
  source: { readonly name: string; readonly bytes: Uint8Array },
  settings: PrintSettings & { readonly kind: "deck" },
  tools: DrawTools,
): Promise<Drew<DeckDrawn>> {
  const opened = openPackage(source.bytes, DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? readDeck(opened.doc) : null;
  if (!opened.ok || read === null || !read.ok)
    return { ok: false, why: "unreadable", detail: "it does not open as a deck" };
  const slides = read.model.slides;
  const hidden = slides.flatMap((s, i) => (s.hidden ? [i + 1] : []));
  const shown = slides.flatMap((s, i) => (s.hidden && !settings.hidden ? [] : [i + 1]));
  if (shown.length === 0)
    return { ok: false, why: "asked", detail: "every slide of it is hidden (`· hidden slides too` after its name draws them)" };
  const copy = drawnDeck(opened.doc, read.model);
  const drawn = { name: source.name, bytes: copy === opened.doc ? source.bytes : savePackage(copy) };
  const pdf = await pagesOf(drawn, copy, read.model, shown, settings, tools);
  if (!pdf.ok) return pdf;
  const language = languageOf(opened.doc);
  const p = settings.pages;
  const base = {
    kind: "deck" as const,
    slides: slides.length,
    hidden,
    hiddenDrawn: settings.hidden,
    numbers: pdf.numbers,
    smaller: pdf.smaller,
    language,
    lacks: pdf.pages === null ? [] : deckLacks(read.model, pdf.numbers, pdf.pages, p.as === "notes"),
    faces: faceSwaps(deckFaces(read.model, pdf.numbers, p.as === "notes"), pdf.pages ?? []),
  };
  if (p.as !== "handout")
    return { ok: true, pdf: pdf.pdf, facts: { ...base, pages: p, paper: null, rules: null } };
  const doc = await openObjects(pdf.pdf);
  if (!doc.ok) return { ok: false, why: "unreadable", detail: "LibreOffice's drawing does not read as a PDF" };
  const count = pageTree(doc.doc).length;
  const paper = p.paper ?? paperFor(language);
  const mine = count === shown.length ? shown : Array.from({ length: count }, (_, i) => i + 1);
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
