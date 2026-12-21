// Made-up files to draw as PDF pages: a deck of seven slides with speaker notes, its fourth slide hidden.
import { writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";

const TOPICS = [
  "Tide gauge survey",
  "Where the gauges stand",
  "Cost of new floats",
  "A slide kept back",
  "Repairs by quarter",
  "Who reads the gauges",
  "What we ask the board",
];

const shape = (name: string, type: "title" | "body", idx: number, paras: string[]): GPiece => ({
  kind: "shape",
  name,
  ph: { type, idx },
  body: { paras: paras.map((text) => ({ runs: [{ text }] })) },
});

/** Seven slides, each with its topic as title and "Point one of slide N"…, notes "Notes for slide N", the 4th hidden. */
export const gaugeDeck = (): Uint8Array =>
  writePptx({
    title: "Tide gauges",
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
    slides: TOPICS.map((topic, i) => ({
      layout: "Title and Content",
      pieces: [
        shape("Title 1", "title", 0, [topic]),
        shape("Content 2", "body", 1, ["one", "two", "three"].map((k) => `Point ${k} of slide ${i + 1}`)),
      ],
      notes: [`Notes for slide ${i + 1}: start with the east mole.`, "Then take questions."],
      ...(i === 3 ? { hidden: true } : {}),
    })),
    charts: [],
    media: [],
  });
