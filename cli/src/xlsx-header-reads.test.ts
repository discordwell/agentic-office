// A table's header reads in Excel. Excel draws a table style's font colour over a cell's where the cell's equals its
// cell style's, so a pale fill set on a header after its table was made showed the style's white font on it: such a
// fill now gives the cell a font colour of its own, the theme's text or background colour, whichever reads on that
// fill. And a save's receipt puts a ⚑ on text it gave a colour or fill, a new table's header in its style's own font
// and fill included, that Excel draws below 4.5 to 1, from the file's own theme; a width it set leaves the ink as it
// was, and puts none.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import {
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import { readWorkbook } from "@agentic-office/service/core/sml";
import type { PartName } from "@agentic-office/types";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Fares": a header with no look of its own over four ferry routes, and a note under them. */
function fares(): Uint8Array {
  const s = new XSheet("Fares");
  s.line(1, 1, ["Route", "Adult", "Child", "Car"].map((v) => ({ v })));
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

const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/** The workbook given a theme part of its own: the Office theme's colours, but for those in `own`. */
function withTheme(book: Uint8Array, own: Readonly<Record<string, string>>): Uint8Array {
  const office: [string, string][] = [
    ["dk1", "000000"],
    ["lt1", "FFFFFF"],
    ["dk2", "44546A"],
    ["lt2", "E7E6E6"],
    ["accent1", "4472C4"],
    ["accent2", "ED7D31"],
    ["accent3", "A5A5A5"],
    ["accent4", "FFC000"],
    ["accent5", "5B9BD5"],
    ["accent6", "70AD47"],
    ["hlink", "0563C1"],
    ["folHlink", "954F72"],
  ];
  const scheme = office
    .map(([slot, rgb]) => `<a:${slot}><a:srgbClr val="${own[slot] ?? rgb}"/></a:${slot}>`)
    .join("");
  const theme = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:theme xmlns:a="${A}" name="Own"><a:themeElements><a:clrScheme name="Own">${scheme}</a:clrScheme><a:fontScheme name="Own"><a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme name="Own"><a:fillStyleLst/><a:lnStyleLst/><a:effectStyleLst/><a:bgFillStyleLst/></a:fmtScheme></a:themeElements></a:theme>`;
  const o = openPackage(book, DEFAULT_LIMITS, ["spreadsheet"]);
  if (!o.ok) throw new Error("the workbook does not open");
  const text = (part: string): string => {
    const x = partXml(o.doc, part as PartName);
    if (x?.ok !== true) throw new Error(`no ${part}`);
    return x.xml.text;
  };
  const [types, rels] = ["/[Content_Types].xml", "/xl/_rels/workbook.xml.rels"];
  const r = replaceParts(o.doc, [
    { part: "/xl/theme/theme1.xml" as PartName, text: theme },
    {
      part: types as PartName,
      text: text(types).replace(
        "</Types>",
        '<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>',
      ),
    },
    {
      part: rels as PartName,
      text: text(rels).replace(
        "</Relationships>",
        `<Relationship Id="rIdOwnTheme" Type="${R}/theme" Target="theme/theme1.xml"/></Relationships>`,
      ),
    },
  ]);
  if (!r.ok) throw new Error(r.refusal.reason);
  return savePackage(r.doc);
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

describe("the font colour a fill on a table's header gives", () => {
  it.each([
    ["navy", "1F4E79", "FFFFFF"],
    ["mid blue", "4472C4", "FFFFFF"],
    ["pale blue", "DDEBF7", "000000"],
  ])(
    "is the theme's text or background colour, whichever reads on it: %s takes %s's %s",
    async (_name, fill, ink) => {
      const file = written("Fares.xlsx", fares());
      await runAo(["open", file], NO_RENDERER);
      await looked(file, ["A1:D5: table Fares"]);
      const receipt = await looked(file, [`A1:D1: fill ${fill}`]);
      expect(cellLook(file, 1, 2)).toEqual({ ownColour: true, colour: ink, fill });
      expect(receipt).not.toMatch(/⚑ Fares!A1/u);
    },
  );

  it("comes from the file's own theme", async () => {
    const file = written("Fares.xlsx", withTheme(fares(), { dk1: "262626", lt1: "FDF8EC" }));
    await runAo(["open", file], NO_RENDERER);
    await looked(file, ["A1:D5: table Fares"]);
    const receipt = await looked(file, ["A1:D1: fill 1F4E79"]);
    expect(cellLook(file, 1, 2)).toEqual({ ownColour: true, colour: "FDF8EC", fill: "1F4E79" });
    expect(receipt).not.toMatch(/⚑ Fares!A1/u);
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

  it("names none where a later save only widens a column under that header", async () => {
    const file = written("Fares.xlsx", fares());
    await runAo(["open", file], NO_RENDERER);
    await looked(file, ["A1:D5: table Fares TableStyleMedium3"]);
    const receipt = await looked(file, ["widths: A 20"]);
    expect(receipt).toContain("format.md line");
    expect(receipt).not.toMatch(/⚑/u);
  });

  it("names none where the table's style draws its header readably", async () => {
    const file = written("Fares.xlsx", fares());
    await runAo(["open", file], NO_RENDERER);
    expect(await looked(file, ["A1:D5: table Fares"])).not.toMatch(/⚑/u);
  });
});
