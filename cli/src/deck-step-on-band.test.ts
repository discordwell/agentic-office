// A step box that lies wholly inside a wordless filled band behind it, as on every swimlane map, stands on a
// background: no overlap ⚑ names the band, at open or after a save that moves the step along its lane. A step that
// crosses the band's edge, and one that lies over a shape holding words, keep their ⚑.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { box, writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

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

const words = (text: string, color?: string) => ({
  paras: [{ runs: [{ text, size: 11, ...(color === undefined ? {} : { color: { rgb: color } }) }] }],
  autofit: "none" as const,
});
const rect = (name: string, at: [number, number, number, number], fill: string, text?: string): GPiece => ({
  kind: "shape",
  name,
  box: box(...at),
  geom: "rect",
  fill: { rgb: fill },
  ...(text === undefined ? {} : { body: words(text, "FFFFFF") }),
});
const step = (name: string, x: number, y: number, text: string): GPiece => ({
  kind: "shape",
  name,
  box: box(x, y, 1.3, 0.6),
  geom: "roundRect",
  fill: { rgb: "FFFFFF" },
  line: { rgb: "1F6F78" },
  body: words(text),
});

/** A two-lane map: step 1 inside the upper band, step 2 across the bands' edge, step 3 on a panel holding words. */
async function opened(): Promise<string> {
  const bytes = writePptx({
    title: "Taper line",
    theme: THEME,
    sectionTitleSize: 40,
    slides: [
      {
        layout: "Title Only",
        pieces: [
          { kind: "shape", name: "Title 1", ph: { type: "title", idx: 0 }, body: words("Taper line") },
          rect("Upper band", [1.6, 2.0, 11.0, 1.1], "EDEDED"),
          rect("Upper lane", [0.5, 2.0, 1.1, 1.1], "2B3F4A", "Ostrel"),
          rect("Lower band", [1.6, 3.1, 11.0, 1.1], "FAFAFA"),
          rect("Lower lane", [0.5, 3.1, 1.1, 1.1], "2B3F4A", "Vandry"),
          rect("Panel", [7.0, 4.6, 5.0, 2.0], "2B3F4A", "tallow notes: hang each taper overnight"),
          step("Step 1", 2.0, 2.25, "1 trim the wicks"),
          step("Step 2", 4.0, 2.8, "2 dip the tapers"),
          step("Step 3", 8.0, 5.6, "3 hang to set"),
        ],
      },
    ],
    charts: [],
    media: [],
  });
  const file = written("Taper line.pptx", bytes);
  if ((await ao("open", file)).exit !== 0) throw new Error("the deck does not open");
  return file;
}

/** The anchor of slide 1's piece whose line `find` matches, and the ⚑ lines under it. */
function pieceOf(file: string, find: RegExp): { anchor: string; flags: string[] } {
  const lines = readFileSync(slidePath(file, 1), "utf8").split("\n");
  const at = lines.findIndex((l) => find.test(l));
  const under = lines.slice(at + 1);
  const end = under.findIndex((l) => !l.startsWith("  "));
  return {
    anchor: /^\{([a-z0-9]+)\}/u.exec(lines[at] ?? "")?.[1] ?? "",
    flags: under.slice(0, end).filter((l) => l.trimStart().startsWith("⚑")),
  };
}

const BAND = /^\{[a-z0-9]+\} rectangle · x 1\.60 y 2\.00 w 11\.00 h 1\.10/u;
const PANEL = /^\{[a-z0-9]+\} rectangle · x 7\.00 y 4\.60 .*tallow notes/u;

it("puts no overlap ⚑ on a step wholly inside its lane's wordless band", async () => {
  const file = await opened();
  const band = pieceOf(file, BAND).anchor;
  const first = pieceOf(file, /trim the wicks/u);
  expect(band).not.toBe("");
  expect(first.flags.filter((f) => f.includes(`{${band}}`))).toEqual([]);
  edit(file, 1, /trim the wicks/u, (l) => l.replace("x 2.00", "x 2.40"));
  const receipt = (await ao("save", file)).text;
  expect(receipt).toContain("1 change written");
  expect(pieceOf(file, /trim the wicks/u).flags.filter((f) => f.includes("overlapping"))).toEqual([]);
  expect(receipt).not.toContain(`{${first.anchor}} rounded rectangle: in front of`);
});

it("keeps the overlap ⚑ of a step across the band's edge and of one over a shape holding words", async () => {
  const file = await opened();
  const band = pieceOf(file, BAND).anchor;
  const panel = pieceOf(file, PANEL).anchor;
  expect(pieceOf(file, /dip the tapers/u).flags).toContainEqual(
    expect.stringMatching(new RegExp(`⚑ in front of rectangle \\{${band}\\}, overlapping it by `, "u")),
  );
  expect(pieceOf(file, /hang to set/u).flags).toContainEqual(
    expect.stringMatching(new RegExp(`⚑ in front of rectangle \\{${panel}\\}, overlapping it by `, "u")),
  );
});
