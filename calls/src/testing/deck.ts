// Small decks for the tests of read and change, written by the bench's generator, and a slide's XML read back.
import { DEFAULT_LIMITS, openPackage, packageParts, partBytes, partXml, replaceParts, savePackage } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { box, writePptx, type GDeck, type GPiece, type GRun, type GSlide } from "@agentic-office/bench/generator/pptx";

const THEME: GDeck["theme"] = {
  name: "Harbour",
  colors: {
    ...{ dk1: "1B1F2A", lt1: "FFFFFF", dk2: "14304A", lt2: "E7E6E6", accent1: "1F4E79", accent2: "C55A11" },
    ...{ accent3: "70AD47", accent4: "FFC000", accent5: "5B9BD5", accent6: "A5A5A5" },
    ...{ hlink: "0563C1", folHlink: "954F72" },
  },
  major: "Calibri Light",
  minor: "Calibri",
};

export const deckOf = (slides: readonly GSlide[], more: Partial<Pick<GDeck, "charts" | "media" | "sections">> = {}): Uint8Array =>
  writePptx({ title: "Harbour plan", theme: THEME, sectionTitleSize: 40, charts: [], media: [], ...more, slides });

type Look = Omit<GRun, "text">;
export const title = (text: string, look: Look = {}): GPiece => ({
  kind: "shape",
  name: "Title 1",
  ph: { type: "title", idx: 0 },
  body: { paras: [{ runs: [{ text, ...look }] }] },
});
/** The content placeholder, a paragraph for each entry: its runs, or its words, two spaces before them for each level. */
export const content = (paras: readonly (string | readonly GRun[])[], look: Look = {}): GPiece => ({
  kind: "shape",
  name: "Content 2",
  ph: { type: "body", idx: 1 },
  body: {
    paras: paras.map((p) =>
      typeof p === "string"
        ? { runs: [{ text: p.trimStart(), ...look }], level: 1 + (p.length - p.trimStart().length) / 2 }
        : { runs: p },
    ),
  },
});
/** The content placeholder whose words are drawn at `scale` percent, as PowerPoint shrinks them to fit. */
export const shrunk = (lines: readonly string[], scale: number): GPiece => ({
  kind: "shape",
  name: "Content 2",
  ph: { type: "body", idx: 1 },
  body: { paras: lines.map((text) => ({ runs: [{ text }] })), autofit: "shrink", fontScale: scale },
});
export const textBox = (name: string, y: number, text: string, look: Look = {}): GPiece => ({
  kind: "shape",
  name,
  textBox: true,
  box: box(1, y, 7, 0.6),
  body: { paras: [{ runs: [{ text, ...look }] }] },
});

/** A plan of a harbour: a title with items and notes, a table, a chart with a picture and a text box. */
export const harbour = (): Uint8Array =>
  deckOf(
    [
      { layout: "Title and Content", pieces: [title("What changes"), content(["Fees rise by 3%", "  For boats over 8 m", [{ text: "Winter " }, { text: "storage", bold: true }, { text: " stays free" }]])], notes: ["Say why the fees rise.", "Thank the crew."] },
      {
        layout: "Title Only",
        pieces: [
          title("Fees by boat"),
          { kind: "table", name: "Fees", box: box(1, 2, 6, 1.6), rows: [["Boat", "2026", "2027"], ["Gig", "120", "124"], ["Yawl", "180", "185"]] },
        ],
        hidden: true,
      },
      {
        layout: "Title Only",
        pieces: [
          title("Visitors"),
          { kind: "chart", name: "Boats", box: box(1, 2, 5, 4), chart: 0 },
          { kind: "picture", name: "Quay", box: box(6.5, 2, 2, 1.5), media: 0, alt: "Boats at the quay" },
          textBox("Source", 6, "Counted at the gate"),
        ],
        transition: "fade",
      },
    ],
    {
      charts: [{ title: "Boats a quarter", categories: ["Q1", "Q2", "Q3"], series: [{ name: "Boats", values: [12, 30, 44] }, { name: "Guests", values: [40, 85, 120] }] }],
      media: [{ w: 80, h: 60, bands: ["1F4E79", "FFC000"] }],
      sections: [{ name: "Plan", slides: [0, 1] }, { name: "Counts", slides: [2] }],
    },
  );

/** The deck with the XML of one of its parts as `edit` makes it. */
export function withPart(file: Uint8Array, name: string, edit: (xml: string) => string): Uint8Array {
  const opened = openPackage(file, DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const xml = partsOf(file).get(name) ?? "";
  const next = edit(xml);
  if (next === xml) throw new Error(`${name} stays as it was`);
  const made = replaceParts(opened.doc, [{ part: name as PartName, text: next }]);
  if (!made.ok) throw new Error(made.refusal.detail);
  return savePackage(made.doc);
}

/** The bytes of a part of a deck's file. */
export function bytesOf(file: Uint8Array, name: string): Uint8Array {
  const opened = openPackage(file, DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partBytes(opened.doc, name) : undefined;
  if (read?.ok !== true) throw new Error(`no part ${name}`);
  return read.bytes;
}

/** The parts of a deck's file by name, "/ppt/slides/slide1.xml": XML as its text, another part as its size. */
export function partsOf(file: Uint8Array): Map<string, string> {
  const opened = openPackage(file, DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  return new Map(
    packageParts(opened.doc).map((p) => {
      const read = partXml(opened.doc, p.name);
      return [p.name as string, read?.ok === true ? read.xml.text : ""] as const;
    }),
  );
}
