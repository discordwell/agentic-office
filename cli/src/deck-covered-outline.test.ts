// Words a piece drawn in front of them covers, where the piece is turned or in a group, on decks the generator writes:
// a turned piece covers by its own outline, not by the box around it, so a square turned in its group whose box
// reaches the words while the square stays clear of them covers nothing, and a square turned by itself whose corner
// reaches into the words covers them. A member of a group covers on its own, and the fact names the group's line as
// the one to move above the words' line, as a member's line cannot leave its group: moving it so clears the cover.
// The covers here are under the 0.05 in an overlap ⚑ takes.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { box, writePptx, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const WORDS = "Lanterns stay lit until the ferry docks";
const THEME = {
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
  major: "Calibri",
  minor: "Calibri",
};

const title = (text: string): GPiece => ({
  kind: "shape",
  name: "Title 1",
  ph: { type: "title", idx: 0 },
  body: { paras: [{ runs: [{ text }] }] },
});
/** A text box at x, its words from x + 0.10 in, at y 3.00. */
const words = (x: number, size: number): GPiece => ({
  kind: "shape",
  name: "Words",
  textBox: true,
  box: box(x, 3, 6, 0.6),
  body: { paras: [{ runs: [{ text: WORDS, size }] }], autofit: "none" },
});
const square = (name: string, x: number, y: number, side: number): GPiece => ({
  kind: "shape",
  name,
  box: box(x, y, side, side),
  geom: "rect",
  fill: { rgb: "1F4E79" },
});

const SLIDES: readonly GSlide[] = [
  {
    // A group turned 45°: its square's box ends 0.03 in into the words; the square's corner is level with the
    // group's middle, 0.45 in above the words' top, and at their top it is left of x 1.68.
    layout: "Title Only",
    pieces: [
      title("Turned group"),
      words(2, 20),
      {
        kind: "group",
        name: "Group",
        box: box(0.9229, 2.1, 1, 1),
        rot: 45,
        children: [square("Square", 0.9229, 2.1, 1)],
      },
    ],
  },
  {
    // A square turned 45° by itself (turned below): its corner 0.04 in into the 14 pt words, level with their middle.
    layout: "Title Only",
    pieces: [title("Turned square"), words(2, 14), square("Tilted", 1.4157, 2.8667, 0.6)],
  },
  {
    // A group in front, its one member 0.03 in into the words.
    layout: "Title Only",
    pieces: [
      title("Group in front"),
      words(1, 20),
      {
        kind: "group",
        name: "Group",
        box: box(0, 2.9, 1.13, 1.13),
        children: [square("Block", 0, 2.9, 1.13)],
      },
    ],
  },
];

/** The generator's deck of SLIDES, its second slide's square turned 45°, opened as a folder. */
async function opened(): Promise<string> {
  const bytes = partsRewritten(
    writePptx({
      title: "Fronts",
      theme: THEME,
      sectionTitleSize: 40,
      slides: SLIDES,
      charts: [],
      media: [],
    }),
    (d) => (d.slides[1] === undefined ? [] : [d.slides[1].part]),
    (xml) => xml.replace(/(name="Tilted"[\s\S]*?<a:xfrm)>/u, '$1 rot="2700000">'),
  );
  const file = written("Fronts.pptx", bytes);
  if ((await ao("open", file)).exit !== 0) throw new Error("the deck does not open");
  return file;
}

const lineOf = (text: string, find: RegExp): string =>
  text.split("\n").find((l) => find.test(l)) ?? "";
const anchorOf = (line: string): string => /\{([a-z0-9]+)\}/u.exec(line)?.[1] ?? "";
const TEXT_BOX = /^\{[a-z0-9]+\} text box · /u;

/** The slide file with the line of `a` and the lines indented under it moved above the line `above` matches. */
function movedAbove(text: string, a: string, above: RegExp): string {
  const lines = text.split("\n");
  const indent = (l: string): number => l.length - l.trimStart().length;
  const k = lines.findIndex((l) => l.trimStart().startsWith(`{${a}} `));
  if (k < 0) throw new Error(`no line of {${a}}`);
  const own = indent(lines[k] ?? "");
  let end = k + 1;
  while (end < lines.length && (lines[end] ?? "") !== "" && indent(lines[end] ?? "") > own) end++;
  const block = lines.splice(k, end - k).map((l) => l.slice(own));
  const at = lines.findIndex((l) => above.test(l));
  lines.splice(at, 0, ...block);
  return lines.join("\n");
}

describe("words under a turned piece", () => {
  it("are not named where only the box around a square turned in its group reaches them", async () => {
    const file = await opened();
    const slide = readFileSync(slidePath(file, 1), "utf8");
    expect(lineOf(slide, TEXT_BOX)).not.toContain("words under");
  });

  it("are named where the corner of a square turned by itself reaches into them", async () => {
    const file = await opened();
    const slide = readFileSync(slidePath(file, 2), "utf8");
    const tilted = anchorOf(lineOf(slide, /^\{[a-z0-9]+\} rectangle\b/u));
    expect({
      tilted: tilted !== "",
      named: lineOf(slide, TEXT_BOX).includes(`words under {${tilted}}`),
    }).toEqual({ tilted: true, named: true });
  });
});

describe("words under a member of a group", () => {
  it("name the group's line to move above theirs, and moving it so clears the cover", async () => {
    const file = await opened();
    const path = slidePath(file, 3);
    const before = readFileSync(path, "utf8");
    const group = anchorOf(lineOf(before, /^\{[a-z0-9]+\} group "Group"/u));
    const member = anchorOf(lineOf(before, /^ +\{[a-z0-9]+\} rectangle\b/u));
    const fact = lineOf(before, TEXT_BOX);
    // The fault's own advice, followed as written: the line it names moved above the words' line.
    const named = /the line of \{([a-z0-9]+)\}/u.exec(fact)?.[1] ?? "";
    writeFileSync(path, movedAbove(before, named, TEXT_BOX));
    const saved = await ao("save", file);
    const after = readFileSync(slidePath(file, 3), "utf8");
    expect({
      advice:
        fact.includes(`words under {${member}}, drawn in front of them at x 1.10 `) &&
        fact.includes(
          `; the line of {${group}}, the group that holds {${member}}, moved above this one draws it behind them`,
        ),
      saved: saved.exit,
      covered: lineOf(after, TEXT_BOX).includes("words under"),
      behind: after.indexOf(`{${group}} group`) < after.search(/^\{[a-z0-9]+\} text box · /mu),
    }).toEqual({ advice: true, saved: 0, covered: false, behind: true });
  });
});
