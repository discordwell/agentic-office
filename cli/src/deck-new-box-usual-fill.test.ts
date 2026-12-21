// A deck whose text pieces are mostly filled boxes, white words on an accent fill: deck.md says the usual colours
// stand on a piece's own fill, and a new text box whose line names those colours gets the fill, as its neighbours
// have it, never white words on the white slide.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { box, writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { drawColor, masterOf, readDeck } from "@agentic-office/service/core/pml";
import { afterEach, expect, it } from "vitest";
import { ao, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const plate = (name: string, x: number, y: number, text: string): GPiece => ({
  kind: "shape",
  name,
  textBox: true,
  box: box(x, y, 3.8, 0.85),
  fill: { slot: "accent1" },
  body: { paras: [{ runs: [{ text, size: 16, color: { rgb: "FFFFFF" } }] }], autofit: "none" },
});

const title = (text: string): GPiece => ({
  kind: "shape",
  name: "Title 1",
  ph: { type: "title", idx: 0 },
  body: { paras: [{ runs: [{ text }] }] },
});

/** Two white slides of name plates: white words, each on its own accent1 fill. */
const deck = (): Uint8Array =>
  writePptx({
    title: "Slipway crew",
    theme: {
      name: "Office",
      colors: {
        dk1: "000000",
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
    slides: [
      {
        layout: "Title Only",
        pieces: [
          title("Slipway crew"),
          plate("p1", 0.9, 2, "Odo Venn"),
          plate("p2", 4.9, 2, "Brin Jory"),
          plate("p3", 0.9, 3, "Sela Marrow"),
        ],
      },
      {
        layout: "Title Only",
        pieces: [title("Night crew"), plate("p4", 0.9, 2, "Keld Varrow"), plate("p5", 4.9, 2, "Wyn Dask")],
      },
    ],
    charts: [],
    media: [],
  });

/** The fill, as drawn, of slide 1's piece that holds `words`; null for a piece with none. */
function fillOf(file: string, words: string): string | null {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const deck = readDeck(opened.doc);
  if (!deck.ok) throw new Error("the deck does not read");
  const s = deck.model.slides[0];
  const master = s === undefined ? null : masterOf(deck.model, s);
  if (s === undefined || master === null) throw new Error("no slide 1");
  const p = s.pieces.find((x) =>
    x.text?.paragraphs.some((y) => y.runs.some((r) => r.kind === "text" && r.text === words)),
  );
  if (p === undefined) throw new Error(`no piece holds ${words}`);
  return typeof p.fill === "object" ? drawColor(p.fill, { theme: master.theme.colors, map: master.clrMap }).rgb : null;
}

it("says in deck.md that the usual colours stand on a piece's own fill", async () => {
  const file = written("Slipway crew.pptx", deck());
  expect((await ao("open", file)).exit).toBe(0);
  expect(readFileSync(join(`${file}.ao`, "deck.md"), "utf8")).toMatch(
    /^A text piece's words are FFFFFF on accent1, its own fill, unless its line names other colours\.$/mu,
  );
});

it("fills a new text box whose line names the usual colours of a deck of filled boxes", async () => {
  const file = written("Slipway crew two.pptx", deck());
  expect((await ao("open", file)).exit).toBe(0);
  pieceAdded(file, 1, "text box · x 4.90 y 3.00 w 3.80 h 0.85 · text 16 pt · words FFFFFF on accent1: Mira Tolvan");
  const saved = await ao("save", file);
  expect(saved.text).toMatch(/: its words set to FFFFFF, filled with accent1$/mu);
  const line = readFileSync(slidePath(file, 1), "utf8")
    .split("\n")
    .find((l) => l.endsWith(": Mira Tolvan"));
  expect(line).toMatch(/ on accent1: Mira Tolvan$/u);
  expect(line).not.toContain("⚑");
  expect(readFileSync(slidePath(file, 1), "utf8")).not.toMatch(/too close for a viewer to read/u);
  expect(fillOf(file, "Mira Tolvan")).toBe(fillOf(file, "Sela Marrow"));
  expect(fillOf(file, "Mira Tolvan")).toBe("1F5C8A");
});
