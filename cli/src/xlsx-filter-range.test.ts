// A sheet's filter buttons and rows added below them. A filter sorts and hides only the rows of its range, so rows
// written below it are left out until its range takes them in. The sheet's `# filter buttons on A1:C6` line sets that
// range: the autoFilter's ref, its filter columns (colId counts from the range's left column), a sort over its data
// rows, and the _xlnm._FilterDatabase name Excel writes beside it. A save that fills rows right below the range names
// them and the line that takes them in.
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
import { writeXlsx, XSheet, type XName } from "@agentic-office/bench/generator/xlsx";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const SHEET = "/xl/worksheets/sheet1.xml" as PartName;
const BOOK = "/xl/workbook.xml" as PartName;
/** As Excel writes a filter that was sorted by Points and filtered on Points and on Round. */
const EXCEL_FILTER =
  '<autoFilter ref="A1:C6"><filterColumn colId="0"><filters><filter val="Round 4"/></filters></filterColumn><filterColumn colId="2"><customFilters><customFilter operator="greaterThan" val="10"/></customFilters></filterColumn><sortState ref="A2:C6"><sortCondition descending="1" ref="C2:C6"/></sortState></autoFilter>';
const EXCEL_NAME: XName = {
  name: "_xlnm._FilterDatabase",
  formula: "Results!$A$1:$C$6",
  local: 0,
  hidden: true,
};

/** Sheet "Results": Round, Team, Points over rows 2 to 6, filter buttons on A1:C6. */
function results(): XSheet {
  const s = new XSheet("Results");
  s.line(1, 1, [{ v: "Round" }, { v: "Team" }, { v: "Points" }]);
  for (let r = 2; r <= 6; r++)
    s.line(r, 1, [{ v: `Round ${r}` }, { v: `Team ${r}` }, { v: r * 4 }]);
  s.autoFilter = "A1:C6";
  return s;
}

const partOf = (file: string, part: PartName): string => {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error("the workbook does not open");
  const xml = partXml(opened.doc, part);
  return xml?.ok === true ? xml.xml.text : "";
};

/** The workbook as Excel writes a filtered, sorted sheet: the filter's columns, its sort and its hidden name. */
function excelBook(): string {
  const file = written(
    "Results.xlsx",
    writeXlsx({ title: "Results", sheets: [results()], names: [EXCEL_NAME], date1904: false }),
  );
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error("the workbook does not open");
  const text = partOf(file, SHEET).replace('<autoFilter ref="A1:C6"/>', EXCEL_FILTER);
  const r = replaceParts(opened.doc, [{ part: SHEET, text }]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
  return file;
}

/** As a writer with no hidden name writes it (openpyxl's way): the autoFilter element alone. */
const plainBook = (): string =>
  written(
    "Results.xlsx",
    writeXlsx({ title: "Results", sheets: [results()], names: [], date1904: false }),
  );

const sheetPath = (file: string): string => join(`${file}.ao`, "sheets/Results.md");
const edit = (file: string, change: (t: string) => string): void =>
  writeFileSync(sheetPath(file), change(readFileSync(sheetPath(file), "utf8")));
/** Two rows written below row 6 as row lines, as an agent appends results. */
const twoRows = (t: string): string =>
  t.replace(/^(6 \|.*)$/mu, "$1\n7 | Round 7 | Tarby | 30\n8 | Round 7 | Fellbrook | 9");

const attr = (xml: string, el: string, name: string): string[] =>
  [...xml.matchAll(new RegExp(`<${el}\\b[^>]*\\b${name}="([^"]*)"`, "gu"))].map((m) => m[1] ?? "");
const filterDatabase = (file: string): string | null =>
  /<definedName name="_xlnm\._FilterDatabase"[^>]*>([^<]*)</u.exec(partOf(file, BOOK))?.[1] ?? null;

describe("a sheet's filter buttons", () => {
  it("take rows added below them when the filter's line names the grown range, with the filter's columns, its sort and its name", async () => {
    const file = excelBook();
    await runAo(["open", file], NO_RENDERER);
    expect(readFileSync(sheetPath(file), "utf8")).toMatch(/^# filter buttons on A1:C6$/mu);
    edit(file, (t) =>
      twoRows(t).replace(/^# filter buttons on A1:C6$/mu, "# filter buttons on A1:C8"),
    );
    const saved = await runAo(["save", file], NO_RENDERER);
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    const xml = partOf(file, SHEET);
    expect(attr(xml, "autoFilter", "ref")).toEqual(["A1:C8"]);
    expect(attr(xml, "filterColumn", "colId")).toEqual(["0", "2"]);
    expect([...attr(xml, "sortState", "ref"), ...attr(xml, "sortCondition", "ref")]).toEqual([
      "A2:C8",
      "C2:C8",
    ]);
    expect(filterDatabase(file)).toBe("Results!$A$1:$C$8");
    expect(readFileSync(sheetPath(file), "utf8")).toMatch(/^# filter buttons on A1:C8$/mu);
  });

  it("move with their line's left column: a filter column keeps its column, and one the range leaves out goes", async () => {
    const file = excelBook();
    await runAo(["open", file], NO_RENDERER);
    edit(file, (t) => t.replace(/^# filter buttons on A1:C6$/mu, "# filter buttons on B1:C6"));
    const saved = await runAo(["save", file], NO_RENDERER);
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    const xml = partOf(file, SHEET);
    expect(attr(xml, "autoFilter", "ref")).toEqual(["B1:C6"]);
    // Points, column C, was colId 2 from A; from B it is 1. Round, column A, is outside B1:C6.
    expect(attr(xml, "filterColumn", "colId")).toEqual(["1"]);
    expect(filterDatabase(file)).toBe("Results!$B$1:$C$6");
  });

  it("left short by rows a save fills right below them: the receipt names the rows and the line, which then takes them in", async () => {
    const file = plainBook();
    await runAo(["open", file], NO_RENDERER);
    edit(file, twoRows);
    const first = await runAo(["save", file], NO_RENDERER);
    expect(first.exit).toBe(0);
    const named = first.text.split("\n").find((l) => l.includes("rows 7 to 8"));
    expect(named).toContain("`# filter buttons on A1:C8`");
    expect(named).toContain("sheets/Results.md");
    edit(file, (t) => t.replace(/^# filter buttons on A1:C6$/mu, "# filter buttons on A1:C8"));
    const second = await runAo(["save", file], NO_RENDERER);
    expect({ exit: second.exit, text: second.text }).toMatchObject({ exit: 0 });
    expect(attr(partOf(file, SHEET), "autoFilter", "ref")).toEqual(["A1:C8"]);
    // The file had no _xlnm._FilterDatabase name, and the save adds none.
    expect(filterDatabase(file)).toBeNull();
  });

  it("left short by a column a save fills right beside them: the receipt names the column and the line, which then takes it in", async () => {
    const file = plainBook();
    await runAo(["open", file], NO_RENDERER);
    edit(file, (t) => `${t.trimEnd()}\nD1: Twofold\nD2:D6: =C2*2\n`);
    const first = await runAo(["save", file], NO_RENDERER);
    expect(first.exit).toBe(0);
    const named = first.text.split("\n").find((l) => l.includes("column D")) ?? "";
    expect(named).toContain("not in the filter buttons' range A1:C6");
    expect(named).toContain("`# filter buttons on A1:D6`");
    expect(named).toContain("sheets/Results.md");
    expect(named).toContain("of the `#` lines, a save writes this one alone");
    edit(file, (t) => t.replace(/^# filter buttons on A1:C6$/mu, "# filter buttons on A1:D6"));
    const second = await runAo(["save", file], NO_RENDERER);
    expect({ exit: second.exit, text: second.text }).toMatchObject({ exit: 0 });
    expect(attr(partOf(file, SHEET), "autoFilter", "ref")).toEqual(["A1:D6"]);
  });

  it("left short by a column on a sheet the same save renames: the line names the sheet's new file", async () => {
    const file = plainBook();
    await runAo(["open", file], NO_RENDERER);
    const book = join(`${file}.ao`, "book.md");
    writeFileSync(book, readFileSync(book, "utf8").replace(/^1\. Results\b/mu, "1. Standings"));
    edit(file, (t) => `${t.trimEnd()}\nD1: Twofold\nD2:D6: =C2*2\n`);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    const named = saved.text.split("\n").find((l) => l.includes("column D")) ?? "";
    expect(named).toContain("`# filter buttons on A1:D6` in sheets/Standings.md");
  });

  it("are not made by a filter line on a sheet that has none", async () => {
    const s = results();
    s.autoFilter = null;
    const file = written(
      "Results.xlsx",
      writeXlsx({ title: "Results", sheets: [s], names: [], date1904: false }),
    );
    await runAo(["open", file], NO_RENDERER);
    edit(file, (t) => t.replace(/^(# Results: .*)$/mu, "$1\n# filter buttons on A1:C6"));
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(1);
    expect(saved.text).toMatch(/# filter buttons on A1:C6: .*`table`/u);
    expect(attr(partOf(file, SHEET), "autoFilter", "ref")).toEqual([]);
  });
});
