// A new piece's line may centre it on the slide in place of a figure, `x center` and `y middle` (or `centre`, any of
// the three on either axis): each kind of new piece goes to the slide's middle, a table and composed pieces at the
// height they are made, and the receipt says the figures. A part of a line that starts as a box and is none is refused
// with the form, on a new piece's line and on a piece's own, and the piece stays where it is.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { pngOf } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A new deck, 13.33 × 7.50 in, with a slide 2 of `lines`. */
async function deck(name: string, ...lines: string[]): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  writeFileSync(join(dirname(file), "square.png"), pngOf({ w: 24, h: 24, bands: ["1F4E79"] }));
  writeFileSync(
    join(`${file}.ao`, "slides", "01a.md"),
    ['# slide · layout "Title Only"', "title: Medlar jars", ...lines, ""].join("\n"),
  );
  return file;
}

const slide2 = (file: string): string => readFileSync(slidePath(file, 2), "utf8");
const boxes = (file: string, label: RegExp): string[] =>
  [...slide2(file).matchAll(/^\{[a-z0-9]+\} (.*?) · (x \S+ y \S+ w \S+ h \S+)/gmu)].flatMap((m) =>
    label.test(m[1] ?? "") ? [m[2] ?? ""] : [],
  );
const FORM = "`x 1.00 y 2.00 w 3.00 h 1.00`; `x center` and `y middle` centre the piece on the slide";

describe("a new piece centred by its line", () => {
  it("puts pictures, text boxes and a chart in the slide's middle and says the figures", async () => {
    const file = await deck(
      "Medlar centred.pptx",
      "picture · x center y 2.00 w 1.00 h 1.00: square.png",
      "  alt: A square",
      "text box · x centre y 3.20 w 3.00 h 0.60: Wash first",
      "text box · x 0.60 y center w 2.00 h 0.60: Label later",
      "chart column · x middle y 4.50 w 6.00 h 2.20",
      "  categories: may · june",
      '  series "jars": 12 · 15',
    );
    const s = await ao("save", file);
    expect(s.exit).toBe(0);
    expect(boxes(file, /^picture/u)).toEqual(["x 6.17 y 2.00 w 1.00 h 1.00"]);
    expect(boxes(file, /^text box/u)).toEqual(["x 5.17 y 3.20 w 3.00 h 0.60", "x 0.60 y 3.45 w 2.00 h 0.60"]);
    expect(boxes(file, /^chart/u)).toEqual(["x 3.67 y 4.50 w 6.00 h 2.20"]);
    expect(s.text).toContain('a text box added, centred across the slide at x 5.17: "Wash first"');
    expect(s.text).toContain('a text box added, centred down the slide at y 3.45: "Label later"');
    expect(s.text).toContain("a column chart added, centred across the slide at x 3.67");
  });

  it("puts a table and composed pieces in the middle at the height they are made", async () => {
    const file = await deck("Medlar shelves.pptx");
    expect((await ao("save", file)).exit).toBe(0);
    pieceAdded(file, 2, "table · x center y middle w 5.00 h 3.00\n  | shelf | jars |\n  | top | 12 |");
    const s = await ao("save", file);
    expect(s.exit).toBe(0);
    expect(s.text).toContain("a table of 2 rows added, centred across the slide at x 4.17");
    const [x, y, , h] = (boxes(file, /^table/u)[0] ?? "").split(/ ?[xywh] /u).slice(1).map(Number);
    expect(x).toBe(4.17);
    expect((y ?? 0) + (h ?? 0) / 2).toBeCloseTo(3.75, 1);

    const other = await deck("Medlar steps.pptx", "pieces · row · x center y middle w 6.00 h 1.80", "  - heading: Fill", "  - heading: Label");
    expect((await ao("save", other)).exit).toBe(0);
    const [gx, gy, gw, gh] = (boxes(other, /^group/u)[0] ?? "").split(/ ?[xywh] /u).slice(1).map(Number);
    expect([gx, gw]).toEqual([3.67, 6]);
    expect((gy ?? 0) + (gh ?? 0) / 2).toBeCloseTo(3.75, 1);
  });

  it("figures the middle from the slide size the same save sets", async () => {
    const file = await deck("Medlar square.pptx", "text box · x center y 5.00 w 3.00 h 0.60: Wash first");
    const path = join(`${file}.ao`, "deck.md");
    writeFileSync(path, readFileSync(path, "utf8").replace(/^slide size: .*$/mu, "slide size: 10.00 × 7.50 in"));
    expect((await ao("save", file)).exit).toBe(0);
    expect(boxes(file, /^text box/u)).toEqual(["x 3.50 y 5.00 w 3.00 h 0.60"]);
  });
});

describe("a part of a line that is no box", () => {
  it("is refused with the form on a new piece's line, whose lines stay as written", async () => {
    const lines = ["table · x left y 2.00 w 5.00 h 1.00", "  | shelf | jars |", "  | top | 12 |", "picture · x 1.00 y 5.00 w 1.00: square.png", "  alt: A square"];
    const file = await deck("Medlar left.pptx", ...lines);
    const s = await ao("save", file);
    expect(s.exit).toBe(1);
    expect(s.text).toContain(`"x left y 2.00 w 5.00 h 1.00" is no box: a line gives its x, y, w and h in that order, as figures in inches from the slide's top left, ${FORM}`);
    expect(s.text).toContain('"x 1.00 y 5.00 w 1.00" is no box');
    expect(slide2(file)).toContain(lines.join("\n"));
  });

  it("is refused with the form on a piece's own line, and the piece stays while the line's words are written", async () => {
    const file = await deck("Medlar own.pptx", "text box · x 1.00 y 3.20 w 3.00 h 0.60: Wash first");
    expect((await ao("save", file)).exit).toBe(0);
    edit(file, 2, /Wash first/u, (l) => l.replace("x 1.00", "x right").replace("Wash", "Dry"));
    const s = await ao("save", file);
    expect(s.exit).toBe(1);
    expect(s.text).toContain(`"x right y 3.20 w 3.00 h 0.60" is no box`);
    expect(s.text).toContain('"Wash first" → "Dry first"');
    edit(file, 2, /Dry first/u, (l) => l.replace("x right", "x centre"));
    expect((await ao("save", file)).exit).toBe(0);
    expect(boxes(file, /^text box/u)).toEqual(["x 5.17 y 3.20 w 3.00 h 0.60"]);
  });
});
