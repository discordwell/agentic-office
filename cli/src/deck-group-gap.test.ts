// A diagram drawn as one group of rungs, right-aligned tick labels and columns, laid out by position. A new text box
// in an empty gap inside the group's frame meets none of its members, so no overlap ⚑ names the group; one across a
// column's edge keeps its ⚑. A line of words alone after a tick label in the middle of the ticks asks no row add: it is
// refused, and nothing in the group moves or resizes; and a new piece's line among the members is refused without
// the advice to write its words alone, which would ask for that row add.
import { readFileSync, writeFileSync } from "node:fs";
import { box, writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const rect = (name: string, at: [number, number, number, number], fill: string): GPiece => ({
  kind: "shape",
  name,
  box: box(...at),
  geom: "rect",
  fill: { rgb: fill },
});
const tick = (text: string, y: number): GPiece => ({
  kind: "shape",
  name: `tick ${text}`,
  textBox: true,
  box: box(0.9, y, 0.7, 0.36),
  body: { paras: [{ runs: [{ text, size: 12 }], align: "r" }], autofit: "none" },
});

const MEMBERS: readonly GPiece[] = [
  rect("rung 0", [1.7, 6.0, 9.0, 0.01], "BBBBBB"),
  tick("0", 5.82),
  rect("rung 50", [1.7, 4.5, 9.0, 0.01], "BBBBBB"),
  tick("50", 4.32),
  rect("rung 100", [1.7, 3.0, 9.0, 0.01], "BBBBBB"),
  tick("100", 2.82),
  rect("column tamsk", [2.5, 4.2, 1.2, 1.8], "3A7D44"),
  rect("column orvel", [5.5, 3.6, 1.2, 2.4], "3A7D44"),
  rect("column pelly", [8.5, 3.3, 1.2, 2.7], "3A7D44"),
];

const deck = (): Uint8Array =>
  writePptx({
    title: "Tamsk counts",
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
            body: { paras: [{ runs: [{ text: "Tamsk counts" }] }] },
          },
          { kind: "group", name: "tamsk counts", box: box(0.9, 2.82, 9.8, 3.19), children: MEMBERS },
        ],
      },
    ],
    charts: [],
    media: [],
  });

async function opened(): Promise<{ file: string; path: string; text: string }> {
  const file = written("Tamsk counts.pptx", deck());
  if ((await ao("open", file)).exit !== 0) throw new Error("the deck does not open");
  const path = slidePath(file, 1);
  return { file, path, text: readFileSync(path, "utf8") };
}

/** The slide's file with `line` written before its notes line. */
const withLine = (text: string, line: string): string => text.replace(/^notes /mu, `${line}\nnotes `);

/** The ⚑ lines under the line holding `words`. */
function flagsOf(path: string, words: string): string[] {
  const lines = readFileSync(path, "utf8").split("\n");
  const at = lines.findIndex((l) => l.endsWith(words));
  const under = lines.slice(at + 1);
  return under.slice(0, under.findIndex((l) => !l.startsWith("  ⚑")));
}

it("puts no overlap ⚑ on a new text box in a gap inside a group's frame", async () => {
  const { file, path, text } = await opened();
  writeFileSync(path, withLine(text, "text box · x 3.90 y 5.00 w 1.20 h 0.36: between columns"));
  const out = await ao("save", file);
  expect(out.text).toContain("a text box added");
  expect(flagsOf(path, ": between columns").filter((l) => l.includes("overlapping"))).toEqual([]);
});

it("keeps the overlap ⚑ of a new text box across a column's edge", async () => {
  const { file, path, text } = await opened();
  writeFileSync(path, withLine(text, "text box · x 2.00 y 5.00 w 1.20 h 0.36: across a column"));
  await ao("save", file);
  expect(flagsOf(path, ": across a column")).toContainEqual(
    expect.stringMatching(/^ {2}⚑ in front of group "tamsk counts" \{[a-z0-9]+\}, overlapping it by /u),
  );
});

it("refuses words alone after a tick in the middle of the ticks, moving nothing", async () => {
  const { file, path, text } = await opened();
  const fifty = text.split("\n").find((l) => / text box · x 0\.90 y 4\.32 /u.test(l)) ?? "";
  expect(fifty).not.toBe("");
  writeFileSync(path, text.replace(`${fifty}\n`, `${fifty}\n  75\n`));
  const before = readFileSync(file);
  const out = await ao("save", file);
  expect(out.text).toContain("ends no such row: give the line its box");
  expect(readFileSync(file).equals(before)).toBe(true);
});

it("names no words-alone route for a new piece's line among a group's members", async () => {
  const { file, path, text } = await opened();
  const fifty = text.split("\n").find((l) => / text box · x 0\.90 y 4\.32 /u.test(l)) ?? "";
  writeFileSync(path, text.replace(`${fifty}\n`, `${fifty}\n  text box: 75\n`));
  const before = readFileSync(file);
  const out = await ao("save", file);
  const refusal = out.text.split("\n").find((l) => l.includes(": not written: ")) ?? "";
  expect(refusal).toContain("give the line its box");
  expect(refusal).not.toContain("words alone");
  expect(readFileSync(file).equals(before)).toBe(true);
});
