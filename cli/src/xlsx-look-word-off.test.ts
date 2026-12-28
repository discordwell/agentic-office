// A shown word a look line states no more, a size, a font, an underline, a strike or an alignment, is taken off its
// cells, by the line without the word, by `no size`, by `plain` or by the line's removal, and each cell keeps the rest
// of its look. The save refused it, saying no cell was without the size when most were. Each result is read from the
// saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { writeXlsx, XSheet, type XStyle } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { withPart } from "./testing/book-part.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
/** The header's look; its underline and strike are put in the made file. */
const HEAD: XStyle = { font: { bold: true, size: 16, name: "Georgia" }, align: "center" };
const SIZE = '<sz val="16"/>';

/** Sheet "Raku": a header of two cells in every word, two rows below; `all`: the rows in the header's look too. */
async function raku(all = false): Promise<string> {
  const s = new XSheet("Raku");
  s.line(1, 1, [{ v: "stint", s: HEAD }, { v: "cones", s: HEAD }]);
  const rest = all ? { s: HEAD } : {};
  s.line(2, 1, [{ v: "bisque", ...rest }, { v: 4, ...rest }]);
  s.line(3, 1, [{ v: "engobe", ...rest }, { v: 7, ...rest }]);
  const made = writeXlsx({ title: "Raku", sheets: [s], names: [], date1904: false });
  const file = written("Raku.xlsx", withPart(made, "xl/styles.xml", SIZE, `<strike/><u/>${SIZE}`));
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  return file;
}

const format = (file: string): string => join(`${file}.ao`, "format.md");
/** The look lines of cells in format.md. */
const looks = (file: string): string[] => readFileSync(format(file), "utf8").split("\n").filter((l) => /^[A-Z]+\d/u.test(l));

/** The book saved with its look lines made those `edit` gives: the receipt and the exit. */
async function saved(file: string, edit: (lines: string[]) => string[]) {
  const text = readFileSync(format(file), "utf8").split("\n");
  const other = text.filter((l) => !/^[A-Z]+\d/u.test(l) && l !== "");
  writeFileSync(format(file), `${[...other, ...edit(looks(file))].join("\n")}\n`);
  return runAo(["save", file], NO_RENDERER);
}

/** The font and side of cell `row`, `col`: "bold 16 Georgia underlined struck center". */
function look(file: string, row: number, col: number): string {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const c = m.model.sheets[0]?.cells.get(row, col);
  const k = c === undefined ? undefined : m.model.styles.classOf(c.xf);
  const f = k?.font;
  const words = [f?.bold === true ? "bold" : "", String(f?.size), String(f?.name), f?.underline == null ? "" : "underlined"];
  return [...words, f?.strike === true ? "struck" : "", k?.align.horizontal ?? ""].filter((w) => w !== "").join(" ");
}

const LINE = "A1:B1: bold · underlined · struck through · align center · size 16 · font Georgia";
const WHOLE = "bold 16 Georgia underlined struck center";

describe("a word taken off a look line", () => {
  it.each([
    ["size 16", "size", "bold 11 Georgia underlined struck center"],
    ["font Georgia", "font", "bold 16 Calibri underlined struck center"],
    ["underlined", "underline", "bold 16 Georgia struck center"],
    ["struck through", "strike", "bold 16 Georgia underlined center"],
    ["align center", "alignment", "bold 16 Georgia underlined struck"],
  ])("goes from its cells and leaves the rest: %s", async (word, none, left) => {
    const file = await raku();
    expect([looks(file), look(file, 1, 2)]).toEqual([[LINE], WHOLE]);
    const without = await saved(file, ([l = ""]) => [l.replace(` · ${word}`, "")]);
    expect([without.exit, look(file, 1, 1), look(file, 1, 2), look(file, 2, 1)]).toEqual([0, left, left, "11 Calibri"]);
    expect(looks(file)).toEqual([LINE.replace(` · ${word}`, "")]);

    const other = await raku();
    const said = await saved(other, ([l = ""]) => [l, `B1: no ${none}`]);
    expect([said.exit, look(other, 1, 1), look(other, 1, 2)]).toEqual([0, WHOLE, left]);
    expect(said.text).toContain(`: no ${none}\n`);
  });

  it("goes with `plain` and with the line's removal", async () => {
    const file = await raku();
    expect((await saved(file, ([l = ""]) => [l, "A1: plain · bold"])).exit).toBe(0);
    expect([look(file, 1, 1), look(file, 1, 2)]).toEqual(["bold 11 Calibri", WHOLE]);
    const gone = await saved(file, () => []);
    expect([gone.exit, look(file, 1, 1), look(file, 1, 2), looks(file)]).toEqual([0, "11 Calibri", "11 Calibri", []]);
  });

  it("goes where every cell of the sheet has it", async () => {
    const file = await raku(true);
    const s = await saved(file, (lines) => lines.map((l) => l.replace(" · underlined", "").replace(" · size 16", "")));
    expect([s.exit, look(file, 1, 1), look(file, 3, 2)]).toEqual([
      0,
      "bold 11 Georgia struck center",
      "bold 11 Georgia struck center",
    ]);
  });

  it("stands on the cells of another line that takes it in the same save", async () => {
    const file = await raku();
    const s = await saved(file, () => ["A3: size 16 · underlined"]);
    expect([s.exit, look(file, 1, 1), look(file, 3, 1)]).toEqual([0, "11 Calibri", "16 Calibri underlined"]);
  });

  it("asks for nothing where no cell of the range has it", async () => {
    const file = await raku();
    const s = await saved(file, ([l = ""]) => [l, "A2:B3: no size"]);
    expect([s.exit, s.text]).toEqual([0, expect.stringMatching(/^Nothing written: /u)]);
  });
});
