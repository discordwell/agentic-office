// ao look --range on a workbook: with one sheet shown, the range is that sheet's and needs no sheet named; with
// more, the refusal names the sheets and the command that works. The copy drawn holds the range as the sheet's print
// area, also where the book's list of names is one empty tag, as openpyxl writes it. A stand-in soffice draws the pages.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { withPart } from "./testing/book-part.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { removeCopies, written } from "./testing/files.ts";
import { drawing } from "./testing/toc.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(() => {
  removeCopies();
  removeCanned();
});

/** Sheet `name`: a row of headings over three rows of a timber and its girth. */
function sheet(name: string, state: XSheet["state"] = "visible"): XSheet {
  const s = Object.assign(new XSheet(name), { state });
  s.line(1, 1, [{ v: "Baulk" }, { v: "Girth" }]);
  ["Medlar", "Wych", "Sallow"].forEach((t, i) => s.line(i + 2, 1, [{ v: t }, { v: 30 + i * 4 }]));
  return s;
}

const book = (name: string, sheets: readonly XSheet[]): string =>
  written(name, writeXlsx({ title: "Timbers", sheets: [...sheets], names: [], date1904: false }));

const look = (file: string): ReturnType<typeof runAo> =>
  runAo(["look", file, "--range", "A1:B3"], drawing([["1"]]));

describe("ao look --range with no sheet named", () => {
  it("draws the range of a workbook's one sheet", async () => {
    const said = await look(book("Garboard.xlsx", [sheet("Garboard")]));
    expect(said.exit).toBe(0);
    expect(said.text).toContain("(Garboard!A1:B3 alone)");
  });

  it("draws the range of the one sheet shown beside a hidden one", async () => {
    const said = await look(
      book("Rowlock.xlsx", [sheet("Rowlock", "hidden"), sheet("Garboard")]),
    );
    expect(said.exit).toBe(0);
    expect(said.text).toContain("(Garboard!A1:B3 alone)");
  });

  it("is refused where two sheets show, with the sheets and the command that names one", async () => {
    const said = await look(book("Timbers.xlsx", [sheet("Garboard"), sheet("Rowlock")]));
    expect(said.exit).not.toBe(0);
    expect(said.text).toContain(
      '--range A1:B3 needs its sheet, as the workbook shows 2: --sheet "Garboard" --range A1:B3 (the sheets are Garboard, Rowlock)',
    );
  });
});

it("is the sheet's print area in the copy drawn of a book whose list of names is one empty tag", async () => {
  const bytes = readFileSync(book("Garboard.xlsx", [sheet("Garboard")]));
  const listed = withPart(bytes, "xl/workbook.xml", "</sheets>", "</sheets><definedNames/>");
  const soffice = cannedSoffice([new Uint8Array()]);
  await runAo(["look", written("Listed.xlsx", listed), "--range", "A1:B3"], soffice.env);
  const sent = modelOf(soffice.sent()[0] ?? new Uint8Array());
  expect(typeof sent === "string" ? sent : sent.model.names).toMatchObject([
    { builtin: "print_area", formula: "Garboard!$A$1:$B$3" },
  ]);
});
