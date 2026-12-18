// A deck save names each line it does not write, and only what of it was not written: words after the `: ` of a piece
// line whose words sit on lines under it, with the form that writes them; a new chart's series colour, whose values
// the save writes. A piece's line copied under a new slide's box is no words of that box. A new text box's size is
// written with it.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, writePptx } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** One slide: a title, and a box of two paragraphs, so its words are on lines under its piece line. */
const fete = (): Uint8Array =>
  writePptx({
    title: "Fete",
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
            body: { paras: [{ runs: [{ text: "Summer fete" }] }] },
          },
          {
            kind: "shape",
            name: "Notice 2",
            textBox: true,
            box: box(1, 2, 8, 1.5),
            body: {
              paras: [
                { runs: [{ text: "Gates open at noon on the green.", size: 18 }] },
                { runs: [{ text: "Bring a flask and a folding chair.", size: 18 }] },
              ],
            },
          },
        ],
      },
    ],
    charts: [],
    media: [],
  });

it("names words moved onto a piece line whose words are on lines under it as not written, with the form that writes them", async () => {
  const file = written("Fete.pptx", fete());
  await ao("open", file);
  const path = slidePath(file, 1);
  const lines = readFileSync(path, "utf8").split("\n");
  const piece = lines.findIndex((l) => /^\{[a-z0-9]+\} text box /u.test(l));
  const child = lines.findIndex((l) => l.includes("Gates open at noon on the green."));
  expect([piece >= 0, child > piece]).toEqual([true, true]);
  const moved = lines.flatMap((l, k) =>
    k === piece ? [`${l}: Gates open at noon on the green.`] : k === child ? [] : [l],
  );
  writeFileSync(path, moved.join("\n"));
  const saved = await ao("save", file);
  const notWritten = saved.text
    .split("\n")
    .slice(saved.text.split("\n").findIndex((l) => l.startsWith("Not written")));
  expect({
    exit: saved.exit,
    named: notWritten.some(
      (l) =>
        l.includes(`line ${piece + 1}`) &&
        l.includes("not written: {") &&
        l.includes(
          'are on the lines under it, not after its line\'s `: `: write "Gates open at noon on the green." on a line of its own under it',
        ),
    ),
  }).toEqual({ exit: 1, named: true });
});

it("names a new chart's series colour as not written, and its values as written", async () => {
  const file = written("Fete.pptx", fete());
  await ao("open", file);
  pieceAdded(
    file,
    1,
    'chart column · x 1.00 y 4.00 w 6.00 h 3.00\n  title: Stalls by hour\n  categories: Noon · One · Two\n  series "Stalls": 12 · 18 · 9 · colour 2E7D32',
  );
  const saved = await ao("save", file);
  const lines = saved.text.split("\n");
  expect({
    added: lines.some((l) => / chart added/u.test(l)),
    colour: lines.filter((l) => l.includes("its colour")),
  }).toEqual({
    added: true,
    colour: [
      expect.stringContaining("not written: its values are written, its colour not:") as unknown,
    ],
  });
});

it("reads a piece's line copied under a new slide's text box as a piece's line, not as the box's words", async () => {
  const file = written("New.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [
      '# slide · layout "Title Only"',
      "title: Gate times",
      "text box · x 0.90 y 5.60 w 11.50 h 0.45: Gates open at noon.",
      "date · x 0.92 y 6.95 w 3.00 h 0.40: 24 June 2027",
      "",
    ].join("\n"),
  );
  const saved = await ao("save", file);
  expect(saved.text.split("\n").filter((l) => l.includes("a text box added"))).toEqual([
    expect.stringMatching(/a text box added: "Gates open at noon\."$/u) as unknown,
  ]);
});

it("writes a new text box's text size in the save that makes the box and its words", async () => {
  const file = written("Fete.pptx", fete());
  await ao("open", file);
  pieceAdded(file, 1, "text box · x 1.00 y 6.00 w 8.00 h 0.50 · text 12 pt: Raffle drawn at four.");
  const saved = await ao("save", file);
  const lines = saved.text.split("\n");
  expect({
    added: lines.some((l) => l.includes('a text box added: "Raffle drawn at four."')),
    size: lines.filter((l) => l.includes("12 pt")),
  }).toEqual({
    added: true,
    size: [
      expect.stringMatching(/: its text set to 12 pt$/u) as unknown,
      expect.stringMatching(/ text box · .* · text 12 pt\b.*: Raffle drawn at four\.$/u) as unknown,
    ],
  });
});
