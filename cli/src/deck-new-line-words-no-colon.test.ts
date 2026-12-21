// A new piece's line that ends with its words and no colon before them, `… · words 7F7F7F on FFFFFF · Oxlip`, or gives
// none where the piece it copies holds words, is refused as the folder is read, saying what to write: the deck is not
// written to find it out. A new member's own size and colours are set on its copy.
import { readFileSync } from "node:fs";
import { box, writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const chip = (name: string, x: number, text: string): GPiece => ({
  kind: "shape",
  name,
  geom: "roundRect",
  box: box(x, 1, 1, 0.4),
  fill: { rgb: "FFFFFF" },
  body: { paras: [{ runs: [{ text, size: 12, color: { rgb: "7F7F7F" } }] }] },
});

const bar = (name: string, x: number): GPiece => ({
  kind: "shape",
  name,
  geom: "rect",
  box: box(x, 1.6, 0.5, 0.1),
  fill: { rgb: "BBBBBB" },
});

/** One slide: a group of two chips of words, "Withy" and "Teasel", and two bars with none, with room to their right. */
const chips = (): Uint8Array =>
  writePptx({
    title: "Skerrow tally",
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
            body: { paras: [{ runs: [{ text: "Skerrow tally" }] }] },
          },
          {
            kind: "group",
            name: "chips",
            box: box(1, 1, 9, 0.7),
            children: [
              bar("bar one", 1),
              bar("bar two", 2),
              chip("chip one", 1, "Withy"),
              chip("chip two", 2.2, "Teasel"),
            ],
          },
        ],
      },
    ],
    charts: [],
    media: [],
  });

async function opened(): Promise<string> {
  const file = written("Skerrow.pptx", chips());
  expect((await ao("open", file)).exit).toBe(0);
  return file;
}

/** The lines typed under the chip that holds "Teasel", in the group. */
const under = (file: string, ...lines: string[]): void =>
  edit(file, 1, /rounded rectangle .*: Teasel$/u, (l) => [l, ...lines].join("\n"));

it.each([
  ["after its colours", " · words 7F7F7F on FFFFFF · Oxlip", "… · words 7F7F7F on FFFFFF: Oxlip"],
  ["after its box", " · Oxlip", "… · x 4.00 y 1.00 w 1.00 h 0.40: Oxlip"],
  ["in two clauses", " · Oxlip · Burdock", "… · x 4.00 y 1.00 w 1.00 h 0.40: Oxlip · Burdock"],
])("refuses a new member's words with no colon %s, and leaves the deck as it is", async (_, end, as) => {
  const file = await opened();
  const was = readFileSync(file);
  under(file, `  rounded rectangle · x 4.00 y 1.00 w 1.00 h 0.40${end}`);
  const saved = await ao("save", file);
  const words = as.slice(as.indexOf(": ") + 2);
  expect(saved.text).toContain(
    `not written: \`${words}\` is no fact of a piece: a piece's words go after a colon, as \`${as}\``,
  );
  expect(saved.text).not.toContain("read back");
  expect(readFileSync(file).equals(was)).toBe(true);
});

it("refuses a new member with no words under one that holds some, and takes one under a bar with none", async () => {
  const file = await opened();
  under(file, "  rounded rectangle · x 4.00 y 1.00 w 1.00 h 0.40");
  edit(file, 1, /rectangle · x 2\.00 y 1\.60 /u, (l) => `${l}\n  rectangle · x 4.00 y 1.60 w 0.50 h 0.10`);
  const saved = await ao("save", file);
  expect(saved.text).toMatch(
    /not written: a new member is a copy of \{[a-z0-9]+\}, the rounded rectangle above it, which holds words, and this line gives none: write them after a colon, as `… · x 4\.00 y 1\.00 w 1\.00 h 0\.40: words`/u,
  );
  expect(saved.text).not.toContain("read back");
  expect(await reread(file, 1)).toMatch(/^ {2}\{[a-z0-9]+\} rectangle · x 4\.00 y 1\.60 w 0\.50 h 0\.10\b/mu);
});

it("sets a new member's own size and colours on its copy", async () => {
  const file = await opened();
  under(file, "  rounded rectangle · x 4.00 y 1.00 w 1.00 h 0.40 · text 9 pt · words FFFFFF on 1F4E79: Oxlip");
  const saved = await ao("save", file);
  expect(saved.exit).toBe(0);
  const line = (await reread(file, 1)).split("\n").find((l) => l.endsWith(": Oxlip")) ?? "";
  expect(line).toMatch(/ · text 9 pt\b.* · words (?:FFFFFF|lt1) on 1F4E79\b/u);
});

it("refuses a line typed under a new member as a paragraph it cannot take", async () => {
  const file = await opened();
  under(file, "  rounded rectangle · x 4.00 y 1.00 w 1.00 h 0.40: Oxlip", "    Burdock");
  const saved = await ao("save", file);
  expect(saved.text).toMatch(/not written: a new member takes one paragraph, and this line stands under the new member on line \d+:/u);
  expect(saved.text).not.toContain("read back");
  const now = await reread(file, 1);
  expect(now).toMatch(/^ {2}\{[a-z0-9]+\} rounded rectangle · x 4\.00 y 1\.00 .*: Oxlip$/mu);
  expect(now).not.toContain("Burdock");
});

it("refuses a new text box's words with no colon, saying what to write", async () => {
  const file = await opened();
  pieceAdded(file, 1, "text box · x 1.00 y 3.00 w 4.00 h 0.50 · text 14 pt · Oxlip");
  const saved = await ao("save", file);
  expect(saved.text).toContain(
    "not written: `Oxlip` is no fact of a piece: a piece's words go after a colon, as `… · text 14 pt: Oxlip`",
  );
});

it.each([
  ["<b>Oxlip</b>", "**Oxlip**"],
  ["Oxlip \\| Burdock", "Oxlip | Burdock"],
])("writes a new text box's words typed %s, which the file shows as %s", async (typed, shown) => {
  const file = await opened();
  pieceAdded(file, 1, `text box · x 1.00 y 3.00 w 4.00 h 0.50: ${typed}`);
  const saved = await ao("save", file);
  expect(saved.text).toMatch(/^Saved Skerrow\.pptx: 1 change written\./mu);
  expect(saved.text).not.toContain("ot written");
  expect(await reread(file, 1)).toContain(`: ${shown}\n`);
});
