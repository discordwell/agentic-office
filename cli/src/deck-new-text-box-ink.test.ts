// A new text box's words are drawn in the colour the theme gives text on the slide, never in the white of the words a
// deck's filled boxes hold; and words a viewer cannot read on what is behind them get a ⚑, which a save that makes them
// so lists among the faults a reply must answer, while white words on a dark fill get none.
import { readFileSync } from "node:fs";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { effectiveRun, readDeck, type DeckModel } from "@agentic-office/service/core/pml";
import { box, writePptx, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const DARK = "1B1F2A";

const title = (text: string): GPiece => ({
  kind: "shape",
  name: "Title 1",
  ph: { type: "title", idx: 0 },
  body: { paras: [{ runs: [{ text }] }] },
});

/** A rounded box filled with a theme colour, its two lines in white, centred. */
const filled = (name: string, y: number, slot: string, lines: readonly string[]): GPiece => ({
  kind: "shape",
  name,
  geom: "roundRect",
  box: box(5.4, y, 3.8, 0.9),
  fill: { slot },
  body: {
    anchor: "ctr",
    paras: lines.map((text) => ({
      align: "ctr" as const,
      runs: [{ text, size: 15, color: { rgb: "FFFFFF" } }],
    })),
  },
});

const textBox = (name: string, text: string, rgb: string | null): GPiece => ({
  kind: "shape",
  name,
  textBox: true,
  box: box(0.8, 5.6, 3.6, 0.6),
  body: { paras: [{ runs: [{ text, size: 15, ...(rgb === null ? {} : { color: { rgb } }) }] }] },
});

/** Slides 2 to 4 each hold two filled boxes of white words; slide 2 also holds `extra`. */
function crews(extra: readonly GPiece[]): Uint8Array {
  const chart = (k: number): GSlide => ({
    layout: "Title Only",
    pieces: [
      title(`Dock rota ${k}`),
      filled(`Box ${k}a`, 1.9, "accent1", ["Brisa Tolmer", "Netloft Byre"]),
      filled(`Box ${k}b`, 3.4, "tx2", ["Tolvar Ensby", "Sorrel Gate"]),
      ...(k === 2 ? extra : []),
    ],
  });
  return writePptx({
    title: "Dock rota",
    theme: {
      name: "Office",
      colors: {
        dk1: DARK,
        lt1: "FFFFFF",
        dk2: "44546A",
        lt2: "E7E6E6",
        accent1: "1F5C8A",
        accent2: "ED7D31",
        accent3: "A5A5A5",
        accent4: "FFC000",
        accent5: "5B9BD5",
        accent6: "70AD47",
        hlink: "0563C1",
        folHlink: "954F72",
      },
      major: "Calibri Light",
      minor: "Calibri",
    },
    sectionTitleSize: 40,
    slides: [{ layout: "Title Only", pieces: [title("Dock rota")] }, chart(2), chart(3), chart(4)],
    charts: [],
    media: [],
  });
}

function model(file: string): DeckModel {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const deck = readDeck(opened.doc);
  if (!deck.ok) throw new Error("the deck does not read");
  return deck.model;
}

/** The colour slide n draws the first words of its piece that holds `words` in. */
function inkOf(file: string, n: number, words: string): string | null {
  const d = model(file);
  const s = d.slides[n - 1];
  const i = s?.pieces.findIndex((p) =>
    p.text?.paragraphs.some((x) => x.runs.some((r) => r.kind === "text" && r.text === words)),
  );
  if (s === undefined || i === undefined || i < 0) return null;
  return effectiveRun(d, s, { piece: [i] }, 0, 0).color.rgb.toUpperCase();
}

const UNSEEN =
  /^ {2}⚑ a viewer can hardly read these words, in nearly the colour behind them: write `words tx1 on FFFFFF` in its line$/u;

describe("a new text box in a deck whose filled boxes hold white words", () => {
  it("draws its words in the theme's text colour, not white", async () => {
    const file = written("Dock rota.pptx", crews([]));
    expect((await ao("open", file)).exit).toBe(0);
    pieceAdded(file, 3, "text box · x 5.40 y 5.45 w 3.80 h 0.85\n  Ebbe Marisk\n  Tamsel Ware");
    const save = await ao("save", file);
    expect(save.text).toMatch(/a text box added: "Ebbe Marisk \/ Tamsel Ware"/u);
    expect(inkOf(file, 3, "Ebbe Marisk")).toBe(DARK);
    expect(readFileSync(slidePath(file, 3), "utf8")).not.toMatch(/⚑ a viewer can hardly read/u);
  });
});

describe("words drawn in the colour behind them", () => {
  it("get a ⚑ that names what to write, and white words on a fill get none", async () => {
    const white = textBox("TextBox 9", "Quill Morrow", "FFFFFF");
    const file = written("Dock rota.pptx", crews([white]));
    expect((await ao("open", file)).exit).toBe(0);
    const text = readFileSync(slidePath(file, 2), "utf8");
    const lines = text.split("\n");
    const at = lines.findIndex((l) => /: Quill Morrow$/u.test(l));
    const after = lines.slice(at + 1);
    const under = after.slice(0, after.findIndex((l) => !l.startsWith("  ⚑")));
    expect(under.filter((l) => UNSEEN.test(l))).toHaveLength(1);
    expect(text.match(/⚑ a viewer can hardly read/gu)?.length).toBe(1);
    edit(file, 2, /: Quill Morrow$/u, (l) => l.replace("words FFFFFF on", "words tx1 on"));
    await ao("save", file);
    expect(inkOf(file, 2, "Quill Morrow")).toBe(DARK);
    expect(readFileSync(slidePath(file, 2), "utf8")).not.toMatch(/⚑ a viewer can hardly read/u);
  });

  it("made so by a save are a fault its receipt lists", async () => {
    const file = written("Dock rota.pptx", crews([textBox("TextBox 9", "Quill Morrow", null)]));
    expect((await ao("open", file)).exit).toBe(0);
    edit(file, 2, /: Quill Morrow$/u, (l) => {
      const colon = l.lastIndexOf(": ");
      const head = l.slice(0, colon).replace(/ · words \S+ on \S+/u, "");
      return `${head} · words FFFFFF on FFFFFF${l.slice(colon)}`;
    });
    const save = await ao("save", file);
    expect(inkOf(file, 2, "Quill Morrow")).toBe("FFFFFF");
    const faults = save.text.slice(save.text.indexOf("Faults new since ao open"));
    expect(faults).toMatch(
      /^- slides\/02-\w+\.md line \d+ \{\w+\} text box: ⚑ a viewer can hardly read these words, /mu,
    );
  });
});
