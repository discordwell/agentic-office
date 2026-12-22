// A deck of short slides whose speaker notes a test gives, on a notes master that sets them at 12 pt.
import { writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";

export const COLORS = {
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
};

const shape = (name: string, type: "title" | "body", idx: number, text: string): GPiece => ({
  kind: "shape",
  name,
  ph: { type, idx },
  body: { paras: [{ runs: [{ text }] }] },
});

/** A slide for each of `notes`, titled "Raku 1", "Raku 2" and so on, its notes a paragraph each. */
export const rakuDeck = (notes: readonly (readonly string[])[]): Uint8Array =>
  writePptx({
    title: "Raku",
    theme: { name: "Office", colors: COLORS, major: "Calibri", minor: "Calibri" },
    sectionTitleSize: 40,
    slides: notes.map((paras, i) => ({
      layout: "Title and Content",
      pieces: [
        shape("Title 1", "title", 0, `Raku ${i + 1}`),
        shape("Content 2", "body", 1, `Verse on pot ${i + 1}`),
      ],
      notes: [...paras],
    })),
    charts: [],
    media: [],
  });
