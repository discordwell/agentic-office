// The way from a sheet's filter buttons to a table. A table made over the whole of the filter's range takes the buttons
// over with their criteria and sort, and the sheet's own filter goes, as Format as Table leaves it in Excel; the filter's
// line taken out takes the buttons off, and the rows they hid show again.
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
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const SHEET = "/xl/worksheets/sheet1.xml" as PartName;
const BOOK = "/xl/workbook.xml" as PartName;
const TABLE = "/xl/tables/table1.xml" as PartName;
/** Points over 10, as Excel writes it with a sort by Points; the rows it hides carry `hidden`. */
const CRITERIA =
  '<filterColumn colId="1"><customFilters><customFilter operator="greaterThan" val="10"/></customFilters></filterColumn>';
const SORT = '<sortState ref="B2:C6"><sortCondition descending="1" ref="C2:C6"/></sortState>';

const packageOf = (file: string) => {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error("the workbook does not open");
  return opened.doc;
};
const partOf = (file: string, part: PartName): string => {
  const xml = partXml(packageOf(file), part);
  return xml?.ok === true ? xml.xml.text : "";
};

/** Sheet "Results": Round, Team, Points in rows 2 to 6; filter buttons on B1:C6 hide rows 2 and 3, under 10 points. */
function results(): string {
  const s = new XSheet("Results");
  s.line(1, 1, [{ v: "Round" }, { v: "Team" }, { v: "Points" }]);
  for (let r = 2; r <= 6; r++) s.line(r, 1, [{ v: `Round ${r}` }, { v: `Team ${r}` }, { v: r * 3 + 1 }]);
  s.autoFilter = "B1:C6";
  const name = { name: "_xlnm._FilterDatabase", formula: "Results!$B$1:$C$6", local: 0, hidden: true };
  const file = written("Results.xlsx", writeXlsx({ title: "Results", sheets: [s], names: [name], date1904: false }));
  const text = partOf(file, SHEET)
    .replace('<autoFilter ref="B1:C6"/>', `<autoFilter ref="B1:C6">${CRITERIA}${SORT}</autoFilter>`)
    .replaceAll(/<row r="([23])"/gu, '<row r="$1" hidden="1"');
  const r = replaceParts(packageOf(file), [{ part: SHEET, text }]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
  return file;
}

/** The book opened, `edit` made to its sheet's file and `look` put on a line of format.md, saved. */
async function saved(file: string, edit: (sheet: string) => string, look?: string): Promise<{ exit: number; text: string }> {
  await runAo(["open", file], NO_RENDERER);
  const at = (path: string): string => join(`${file}.ao`, path);
  const sheet = readFileSync(at("sheets/Results.md"), "utf8");
  expect(sheet).toMatch(/^# filter buttons on B1:C6$/mu);
  writeFileSync(at("sheets/Results.md"), edit(sheet));
  if (look !== undefined)
    writeFileSync(at("format.md"), readFileSync(at("format.md"), "utf8").replace(/^## Results$/mu, `## Results\n${look}`));
  return runAo(["save", file], NO_RENDERER);
}
const asIs = (t: string): string => t;
const noFilter = (t: string): string => t.replace(/^# filter buttons on B1:C6\n/mu, "");
const hidden = (file: string): number => partOf(file, SHEET).match(/<row [^>]*hidden="1"/gu)?.length ?? 0;

describe("a table made over a sheet's filter buttons", () => {
  it("takes them over with their criteria and sort, each column's by its place in the table", async () => {
    const file = results();
    const r = await saved(file, asIs, "A1:C6: table Scores");
    expect(r.exit, r.text).toBe(0);
    expect(partOf(file, TABLE)).toContain(
      `<autoFilter ref="A1:C6">${CRITERIA.replace('colId="1"', 'colId="2"')}</autoFilter>${SORT}<tableColumns`,
    );
    expect(partOf(file, SHEET)).not.toContain("<autoFilter");
    expect(partOf(file, BOOK)).not.toContain("definedName");
    expect(hidden(file)).toBe(2);
    expect(r.text).toContain("Results!A1:C6 is now the table Scores, which takes over the filter buttons on B1:C6");
  });

  it("is refused over a part of their range, with the two ways there are", async () => {
    const file = results();
    const r = await saved(file, asIs, "A1:B6: table Scores");
    expect(r.exit).toBe(1);
    expect(r.text).toContain("it holds a part of the sheet's filter on B1:C6");
    expect(r.text).toContain("a range that holds all of B1:C6, its first row the filter's, or take the line `# filter buttons on B1:C6` out");
    expect(partOf(file, SHEET)).toContain("<autoFilter");
  });

  it("goes over a part of it once the same save takes the filter's line out", async () => {
    const file = results();
    const r = await saved(file, noFilter, "A1:B6: table Scores");
    expect(r.exit, r.text).toBe(0);
    expect(partOf(file, TABLE)).toContain('<autoFilter ref="A1:B6"/>');
    expect(partOf(file, SHEET)).not.toContain("<autoFilter");
  });
});

describe("the filter's line taken out of the sheet's file", () => {
  it("takes the buttons off, and the rows they hid show again", async () => {
    const file = results();
    const r = await saved(file, noFilter);
    expect(r.exit, r.text).toBe(0);
    expect(partOf(file, SHEET)).not.toContain("<autoFilter");
    expect(partOf(file, BOOK)).not.toContain("definedName");
    expect(hidden(file)).toBe(0);
    expect(r.text).toContain("the filter buttons on Results!B1:C6 are taken off, and the rows they hid show again: 2 to 3");
    expect(readFileSync(join(`${file}.ao`, "sheets/Results.md"), "utf8")).not.toContain("# filter buttons");
  });

  it("leaves them where a file written anew has lost its other `#` lines too, and says so", async () => {
    const file = results();
    const r = await saved(file, (t) => {
      const [first = "", ...rest] = t.split("\n");
      return [first, ...rest.filter((l) => !l.startsWith("# "))].join("\n").replace("Team 6", "Team six");
    });
    expect(r.exit, r.text).toBe(0);
    expect(partOf(file, SHEET)).toContain("<autoFilter");
    expect(r.text).toContain("the filter buttons on B1:C6 stay, as other `#` lines are gone with theirs");
  });
});
