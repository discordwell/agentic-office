// A new line in the form of a shape a slide shows is a copy of that shape (deck-shape-copy.test.ts), and a new connector
// line is refused with what a save adds instead: no connector, and for words in a box of their own the text box line.
// It never tells the agent to write the words on another piece's line.
import { readFileSync, writeFileSync } from "node:fs";
import { box, writePptx } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** One slide: two rounded boxes of words, joined by a connector. */
const stages = (): Uint8Array =>
  writePptx({
    title: "Bisque stages",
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
            body: { paras: [{ runs: [{ text: "Bisque stages" }] }] },
          },
          {
            kind: "shape",
            name: "Wedging 2",
            geom: "roundRect",
            box: box(1, 2.3, 1.6, 0.8),
            body: { paras: [{ runs: [{ text: "wedge the clay", size: 12 }] }] },
          },
          {
            kind: "shape",
            name: "Pugmill 3",
            geom: "roundRect",
            box: box(4, 2.3, 1.6, 0.8),
            body: { paras: [{ runs: [{ text: "pug the scraps", size: 12 }] }] },
          },
          {
            kind: "connector",
            name: "Arrow 4",
            box: box(2.6, 2.7, 1.4, 0),
            from: "Wedging 2",
            to: "Pugmill 3",
          },
        ],
      },
    ],
    charts: [],
    media: [],
  });

const SHAPE = "rounded rectangle · x 7.00 y 2.30 w 1.60 h 0.80 · text 12 pt: knead the slab";
const FORM = "text box · x 7.00 y 2.30 w 1.60 h 0.80 · text 12 pt: knead the slab";

it("copies a new rounded rectangle and refuses a new connector with the forms a save adds", async () => {
  const file = written("Bisque stages.pptx", stages());
  await ao("open", file);
  const path = slidePath(file, 1);
  const opened = readFileSync(path, "utf8");
  expect(opened).toMatch(/^\{[a-z0-9]+\} rounded rectangle · /mu);
  expect(opened).toMatch(/^\{[a-z0-9]+\} arrow from |^\{[a-z0-9]+\} line from /mu);
  writeFileSync(path, `${opened.trimEnd()}\n${SHAPE}\nconnector · x 5.60 y 2.70 w 1.40 h 0.00\n`);
  const first = await ao("save", file);
  expect({
    exit: first.exit,
    shape: first.text.includes("a rounded rectangle added, a copy of"),
    connector: first.text.includes("not written: a save adds no connector"),
    overwrite: first.text.includes("write the words on that line"),
  }).toEqual({ exit: 1, shape: true, connector: true, overwrite: false });
  // A text box line written in place of the connector's adds the words.
  const kept = readFileSync(path, "utf8")
    .split("\n")
    .flatMap((l) => (l.startsWith("connector · ") ? [FORM.replace("y 2.30", "y 3.50")] : [l]));
  writeFileSync(path, kept.join("\n"));
  const second = await ao("save", file);
  const added = second.text.includes('a text box added: "knead the slab"');
  expect({ exit: second.exit, added }).toEqual({ exit: 0, added: true });
});

it("names a text box line a save takes where the refused shape's line holds a range of sizes", async () => {
  const file = written("Bisque stages.pptx", stages());
  await ao("open", file);
  const path = slidePath(file, 1);
  const opened = readFileSync(path, "utf8");
  // A shape of words in two sizes reads `text 12–30 pt`, and a line copied from it carries that range. The line names
  // a kind of shape the slide does not show, so it is refused with the text box line (one the slide shows is copied).
  const shape = "oval · x 7.00 y 2.30 w 1.60 h 0.80 · text 12–30 pt: knead the rim";
  const form = "text box · x 7.00 y 2.30 w 1.60 h 0.80: knead the rim";
  writeFileSync(path, `${opened.trimEnd()}\n${shape}\n`);
  const first = await ao("save", file);
  expect({
    exit: first.exit,
    form: first.text.includes(`write \`${form}\``),
    range: /write `text box[^`]*12–30 pt/u.test(first.text),
  }).toEqual({ exit: 1, form: true, range: false });
  const kept = readFileSync(path, "utf8")
    .split("\n")
    .map((l) => (l === shape ? form : l));
  writeFileSync(path, kept.join("\n"));
  const second = await ao("save", file);
  const added = second.text.includes('a text box added: "knead the rim"');
  expect({ exit: second.exit, added }).toEqual({ exit: 0, added: true });
});
