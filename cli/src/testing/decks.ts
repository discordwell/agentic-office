// Generated decks for the tests of ao's commands: one of the generator's matrix, one with footers, and parts of a deck
// rewritten.
import { DEFAULT_LIMITS, openPackage, partXml, replaceParts, savePackage } from "@agentic-office/service/core";
import { readDeck, type DeckModel } from "@agentic-office/service/core/pml";
import type { PartName } from "@agentic-office/types";
import { findDeck, generateDeck, writePptx, type GPiece, type GRun } from "@agentic-office/bench/generator/pptx";

/** A deck of the generator's matrix by its id, as bytes. */
export function generatedDeck(id: string): Uint8Array {
  const spec = findDeck(id)?.spec;
  if (spec === undefined) throw new Error(`${id} is not in the generator's matrix`);
  return generateDeck(spec).pptx;
}

const placeholder = (
  name: string,
  type: "title" | "dt" | "ftr" | "sldNum",
  idx: number,
  run: GRun,
): GPiece => ({ kind: "shape", name, ph: { type, idx }, body: { paras: [{ runs: [run] }] } });

/**
 * One slide whose date, footer and slide-number placeholders state no look but the date's own 10 pt, on the
 * generator's master that writes its footers as PowerPoint does (12 pt; the date left, the footer centred, the number
 * right; the face from the theme's minor font, Calibri), with no slide-number field in the layout's placeholder.
 */
export const footerDeck = (): Uint8Array =>
  writePptx({
    title: "Footers",
    theme: {
      name: "Office",
      colors: {
        dk1: "000000",
        lt1: "FFFFFF",
        dk2: "22304A",
        lt2: "E7E6E6",
        accent1: "1F4E79",
        accent2: "C55A11",
        accent3: "70AD47",
        accent4: "FFC000",
        accent5: "5B9BD5",
        accent6: "A5A5A5",
        hlink: "0563C1",
        folHlink: "954F72",
      },
      major: "Cambria",
      minor: "Calibri",
    },
    sectionTitleSize: 40,
    slides: [
      {
        layout: "Title and Content",
        pieces: [
          placeholder("Title 1", "title", 0, { text: "Findings" }),
          placeholder("Date Placeholder 3", "dt", 10, { text: "December 2026", size: 10 }),
          placeholder("Footer Placeholder 4", "ftr", 11, { text: "Confidential draft" }),
          placeholder("Slide Number Placeholder 5", "sldNum", 12, { text: "1", field: "slidenum" }),
        ],
      },
    ],
    charts: [],
    media: [],
    footerStyles: true,
  });

/** XML parts of the deck, chosen from the deck's model, each rewritten by `edit`; every one must change. */
export function partsRewritten(
  bytes: Uint8Array,
  partsOf: (deck: DeckModel) => readonly PartName[],
  edit: (xml: string, part: PartName) => string,
): Uint8Array {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error(`the deck does not open: ${opened.refusal.reason}`);
  const deck = readDeck(opened.doc);
  if (!deck.ok) throw new Error(`the deck does not read: ${deck.refusal.reason}`);
  const parts = partsOf(deck.model);
  if (parts.length === 0) throw new Error("the deck has no such part");
  const texts = parts.map((part) => {
    const read = partXml(opened.doc, part);
    if (read === undefined || !read.ok) throw new Error(`${part} is not an XML part`);
    const text = edit(read.xml.text, part);
    if (text === read.xml.text) throw new Error(`${part} was left as it was`);
    return { part, text };
  });
  const r = replaceParts(opened.doc, texts);
  if (!r.ok) throw new Error(`the parts were not replaced: ${r.refusal.reason}`);
  return savePackage(r.doc);
}
