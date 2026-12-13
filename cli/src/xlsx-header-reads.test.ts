// A table's header reads in Excel. Excel draws a table style's font colour over a cell's where the cell's equals its
// cell style's, so a pale fill set on a header after its table was made showed the style's white font on it: such a
// fill now gives the cell a font colour of its own. And a save's receipt puts a ⚑ on text it styled, a new table's
// header in its style's own font and fill included, that Excel draws below 4.5 to 1, from the file's own theme.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { readWorkbook } from "@agentic-office/service/core/sml";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Fares": a header bold on pale blue over four ferry routes, and a note under them. */
function fares(): Uint8Array {
  const s = new XSheet("Fares");
  s.line(
    1,
    1,
    ["Route", "Adult", "Child", "Car"].map((v) => ({ v, s: "header" as const })),
  );
  const rows: [string, number, number, number][] = [
    ["Quay to Point", 6, 3, 14],
    ["Point to Isle", 9, 4, 21],
    ["Isle to Quay", 12, 6, 28],
    ["Quay to Bluff", 5, 2, 11],
  ];
  rows.forEach((r, i) =>
    s.line(
      i + 2,
      1,
      r.map((v) => ({ v })),
    ),
  );
  s.line(7, 1, [{ v: "Fares rise in the spring." }]);
  return writeXlsx({ title: "Fares", sheets: [s], names: [], date1904: false });
}

/** Lines added under ## Fares in format.md, saved: the receipt. */
async function looked(file: string, lines: readonly string[]): Promise<string> {
  const path = join(`${file}.ao`, "format.md");
  const was = readFileSync(path, "utf8").trimEnd();
  const text = was.includes("## Fares") ? was : `${was}\n## Fares`;
  writeFileSync(path, `${text}\n${lines.join("\n")}\n`);
  return (await runAo(["save", file], NO_RENDERER)).text;
}

/** How cell `at` of the saved sheet holds its font colour and fill. */
function cellLook(file: string, row: number, col: number): Record<string, unknown> {
  const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  const read = o.ok ? readWorkbook(o.doc) : null;
  if (read?.ok !== true) throw new Error("the workbook does not read");
  const m = read.model;
  const c = m.sheets[0]?.cells.get(row, col);
  if (c === undefined) throw new Error("no cell");
  return {
    ownColour: m.styles.xf(c.xf)?.own.color,
    colour: m.styles.classOf(c.xf)?.font.color,
    fill: m.styles.classOf(c.xf)?.fill,
  };
}

describe("a pale fill set on a table's header", () => {
  it("gives the header cells a dark font colour of their own, which Excel draws over the style's white", async () => {
    const file = written("Fares.xlsx", fares());
    await runAo(["open", file], NO_RENDERER);
    await looked(file, ["A1:D5: table Fares"]);
    const receipt = await looked(file, ["A1:D1: fill D9E1F2"]);
    expect(cellLook(file, 1, 2)).toEqual({ ownColour: true, colour: "000000", fill: "D9E1F2" });
    expect(receipt).not.toMatch(/⚑/u);
  });
});

describe("text a save styled that Excel draws below 4.5 to 1", () => {
  it("is named with a ⚑: a new table's header in its style's white on orange, and white words on yellow", async () => {
    const file = written("Fares.xlsx", fares());
    await runAo(["open", file], NO_RENDERER);
    const receipt = await looked(file, [
      "A1:D5: table Fares TableStyleMedium3",
      "A7: color FFFFFF · fill FFFF00",
    ]);
    expect(receipt).toMatch(
      /^- ⚑ Fares!A1:D1: Excel draws the text of its 4 cells in FFFFFF on ED7D31, contrast 2\.8 to 1, under 4\.5/mu,
    );
    expect(receipt).toMatch(
      /^- ⚑ Fares!A7: Excel draws its text in FFFFFF on FFFF00, contrast 1\.1 to 1/mu,
    );
  });

  it("names none where the table's style draws its header readably", async () => {
    const file = written("Fares.xlsx", fares());
    await runAo(["open", file], NO_RENDERER);
    expect(await looked(file, ["A1:D5: table Fares"])).not.toMatch(/⚑/u);
  });
});
