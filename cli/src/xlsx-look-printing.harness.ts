// ao look on a workbook draws the pages that print and no others: --sheet that sheet's alone, and a whole book its
// visible sheets', as many as LibreOffice draws of a book that holds that sheet alone. Another sheet's print area,
// which LibreOffice draws even with its sheet hidden, is not drawn. It runs the real soffice, SOFFICE or the one on
// the PATH.
import { afterEach, describe, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { sofficeOf } from "@agentic-office/host/soffice";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** Sheet `name`: a row of headings over `rows` rows of a label and two numbers. */
function sheet(name: string, rows: number): XSheet {
  const s = new XSheet(name);
  s.line(1, 1, [{ v: name }, { v: "Tallies" }, { v: "Gauges" }]);
  for (let r = 2; r <= rows + 1; r++)
    s.line(r, 1, [{ v: `${name} ${r - 1}` }, { v: r * 3 }, { v: r * 7 }]);
  return s;
}

/** Sheet Seedlings, and with `other` sheet Offcuts in that state, its print area A1:C30. */
function book(name: string, other: XSheet["state"] | null): string {
  const sheets = [sheet("Seedlings", 90)];
  if (other !== null) sheets.push(Object.assign(sheet("Offcuts", 40), { state: other }));
  const names =
    other === null ? [] : [{ name: "_xlnm.Print_Area", formula: "Offcuts!$A$1:$C$30", local: 1 }];
  return written(name, writeXlsx({ title: "Cuttings", sheets, names, date1904: false }));
}

/** The look's page count and the first word of each page it drew. */
async function look(args: string[]): Promise<{ pages: number; firsts: string[] }> {
  const soffice = sofficeOf(process.env);
  if (soffice === null)
    throw new Error("the harness needs LibreOffice: set SOFFICE to its soffice");
  const said = await runAo(["look", ...args], {
    PATH: process.env["PATH"] ?? "",
    SOFFICE: soffice,
  });
  expect(said.exit).toBe(0);
  return {
    pages: Number(/^(\d+) pages in all/mu.exec(said.text)?.[1] ?? 0),
    firsts: [...said.text.matchAll(/^page \d+: (\S+)/gmu)].map((m) => m[1] ?? ""),
  };
}

describe("ao look on a book whose other sheet has a print area", () => {
  it.each([
    ["--sheet Seedlings, Offcuts visible", "visible", ["--sheet", "Seedlings"]],
    ["the whole book, Offcuts hidden", "hidden", []],
  ] as const)(
    "%s: draws as many pages as LibreOffice draws of Seedlings alone, none of them a page of Offcuts",
    async (_what, state, args) => {
      const alone = await look([book("Seedlings.xlsx", null)]);
      const drawn = await look([book("Cuttings.xlsx", state), ...args]);
      expect(alone.pages).toBeGreaterThan(0);
      expect(drawn).toEqual(alone);
    },
  );
});
