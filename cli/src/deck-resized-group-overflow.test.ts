// A group a person resized by its frame draws its members scaled, at heights that are no whole EMU. Words that outgrow
// a member there are saved and flagged as anywhere else, a copied slide's too, and the next command goes on.
import { copyFileSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { box, writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const LONG = "Heron marsh and its long upper boardwalk beyond the sluice gates, open from dawn until dusk";

const card = (name: string, x: number, text: string): GPiece => ({
  kind: "shape",
  name,
  box: box(x, 2, 1.4, 1.13),
  geom: "rect",
  fill: { rgb: "E7E6E6" },
  body: { paras: [{ runs: [{ text }] }] },
});

/** One slide with a group of two cards, drawn 1.00 in high of a child space of 1.31 in. */
const deck = (first: string): Uint8Array =>
  writePptx({
    title: "Marsh walks",
    theme: {
      name: "Office",
      colors: {
        dk1: "000000",
        lt1: "FFFFFF",
        dk2: "44546A",
        lt2: "E7E6E6",
        accent1: "4472C4",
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
          {
            kind: "shape",
            name: "Title 1",
            ph: { type: "title", idx: 0 },
            body: { paras: [{ runs: [{ text: "Marsh walks" }] }] },
          },
          {
            kind: "group",
            name: "Walks",
            box: box(1, 2, 2.5, 1),
            child: box(1, 2, 3, 1.31),
            children: [card("Card 1", 1, first), card("Card 2", 2.6, "Fen")],
          },
        ],
      },
    ],
    charts: [],
    media: [],
  });

it("saves words that outgrow a card of a resized group, and says by how much", async () => {
  const file = written("Marsh walks.pptx", deck("Heron"));
  expect((await ao("open", file)).exit).toBe(0);
  edit(file, 1, /: Heron$/u, (l) => l.replace(/Heron$/u, LONG));
  const saved = await ao("save", file);
  expect(saved.text).not.toMatch(/not ao's state/u);
  expect(saved.exit).toBe(0);
  expect(readFileSync(slidePath(file, 1), "utf8")).toMatch(
    /upper boardwalk.*\n +⚑ overflows by \d\.\d\d in \(needs \d\.\d\d in\)/u,
  );
  const again = await ao("save", file);
  expect(again.exit).toBe(0);
  expect(again.text).toMatch(/Nothing to save/u);
});

it("saves a copy of a slide whose resized group holds a card too full", async () => {
  const file = written("Marsh walks.pptx", deck(LONG));
  expect((await ao("open", file)).exit).toBe(0);
  copyFileSync(slidePath(file, 1), join(`${file}.ao`, "slides", "01a.md"));
  const saved = await ao("save", file);
  expect(saved.text).not.toMatch(/not ao's state/u);
  expect(saved.exit).toBe(0);
  const again = await ao("save", file);
  expect(again.exit).toBe(0);
  expect(again.text).toMatch(/Nothing to save/u);
});
