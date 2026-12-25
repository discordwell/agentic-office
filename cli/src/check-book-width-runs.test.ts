// ao check on a workbook that openpyxl or LibreOffice saved, where a line asks for the width of a column that the file keeps in one entry
// with its neighbours: a script that sets that width alone writes the column a second time, and Excel does not open that.
import { afterEach, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { editedPart } from "./testing/book-part.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

interface Kilns {
  /** The entries of the list of widths: first and last column, and width. */
  readonly cols: readonly (readonly [min: number, max: number, width: number])[];
  readonly program?: string;
  readonly headings?: readonly string[];
}
/** The findings on a sheet "Kilns" of four columns with its headings beside each other. */
async function findings({ cols, program = "compatible / openpyxl 3.1.5", headings = ["Kiln", "Tiles that cracked in the firing", "Fired", "Sold"] }: Kilns): Promise<string[]> {
  const s = new XSheet("Kilns");
  s.cols.push(...cols.map(([min, max, width]) => ({ min, max, width })));
  s.line(1, 1, headings.map((v) => ({ v })));
  for (const [k, name] of ["North", "South", "Yard"].entries()) s.line(k + 2, 1, [{ v: name }, { v: 12 + k }, { v: 40 + k }, { v: 30 + k }]);
  const bytes = editedPart(writeXlsx({ title: "Kilns", sheets: [s], names: [], date1904: false }), "docProps/app.xml", (x) => x.replace(/<Application>[^<]*/u, `<Application>${program}`));
  const { text } = await runAo(["check", written("Kilns.xlsx", bytes)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const RUN = /\. In openpyxl A:D is one entry in the list of widths: end it first \(`ws\.column_dimensions\["A"\]\.max = 1`\) and set C:D 12 again, or a column stands there twice and Excel does not open the file\.$/u;

it("says how to end the run that a column to widen stands in, and which widths it takes along", async () => {
  expect(await findings({ cols: [[1, 4, 12]] })).toEqual([expect.stringMatching(/B1: shows its text cut off .* set that width on B/u)]);
  expect(await findings({ cols: [[1, 4, 12]] })).toEqual([expect.stringMatching(RUN)]);
});

it("says it of a file that LibreOffice saved too, as the next script sets the width there", async () => {
  expect(await findings({ cols: [[1, 4, 12]], program: "LibreOffice/24.2" })).toEqual([expect.stringMatching(RUN)]);
});

it("says it once of three columns that one line widens", async () => {
  const headings = ["Kiln", "Tiles that cracked", "Tiles that we fired", "Tiles that we sold", "Note"];
  const said = await findings({ cols: [[1, 4, 8]], headings });
  expect(said).toEqual([expect.stringMatching(/Set the width of column B to \d+, C to \d+, D to \d+.*\. In openpyxl A:D is one entry in the list of widths: end it first \(`ws\.column_dimensions\["A"\]\.max = 1`\), or a column stands there twice/u)]);
});

it("says nothing of it where the column has its own entry or is the first of its run, or another program saved the file", async () => {
  for (const kilns of [{ cols: [[1, 1, 12], [2, 2, 12], [3, 4, 12]] }, { cols: [[1, 1, 12], [2, 4, 12]] }, { cols: [[1, 4, 12]], program: "Gnumeric" }] satisfies Kilns[]) {
    const said = await findings(kilns);
    expect(said).toEqual([expect.stringContaining("set that width on B")]);
    expect(said[0]).not.toContain("openpyxl");
  }
});
