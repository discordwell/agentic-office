// A sheet's filter buttons moved by their line, on workbooks openpyxl and LibreOffice wrote (testing/other-tools.py made
// them): a sort over the range moves with it and keeps its own header row; no row a criterion hides is left hidden with
// no criterion over it; the buttons never cover a table, whose buttons are its own; and a save is told of rows it
// filled below the range it had, not of rows a changed range leaves out.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { copied, removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const fixture = (name: string): string => copied(join(import.meta.dirname, "testing", name), "Book.xlsx");

const partOf = (file: string, part: string): string => {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error("the workbook does not open");
  const xml = partXml(opened.doc, part as PartName);
  return xml?.ok === true ? xml.xml.text : "";
};
const refs = (xml: string, el: string): string[] =>
  [...xml.matchAll(new RegExp(`<${el}\\b[^>]*\\bref="([^"]*)"`, "gu"))].map((m) => m[1] ?? "");
const hiddenRows = (xml: string): string[] =>
  [...xml.matchAll(/<row\b[^>]*>/gu)]
    .filter((m) => /\bhidden="(1|true)"/u.test(m[0]))
    .map((m) => /\br="(\d+)"/u.exec(m[0])?.[1] ?? "");
const sheetPath = (file: string, sheet: string): string => join(`${file}.ao`, "sheets", `${sheet}.md`);
const edit = (file: string, sheet: string, change: (t: string) => string): void =>
  writeFileSync(sheetPath(file, sheet), change(readFileSync(sheetPath(file, sheet), "utf8")));
const filterLine = (from: string, to: string) => (t: string) =>
  t.replace(new RegExp(`^# filter buttons on ${from}$`, "mu"), `# filter buttons on ${to}`);

describe("filter buttons moved by their line", () => {
  it.each([
    ["openpyxl, whose sort starts at the header row", "openpyxl-filters.xlsx", ["A1:D7", "D2:D7"]],
    ["LibreOffice, whose sort starts below it", "libreoffice-filters.xlsx", ["A2:D7", "A2:A7"]],
  ])("take their sort along: %s", async (_, name, sort) => {
    const file = fixture(name);
    await runAo(["open", file], NO_RENDERER);
    edit(file, "Beta", (t) =>
      filterLine("A1:D5", "A1:D7")(
        t.replace(/^(5 \|.*)$/mu, "$1\n6 | Round 6 | n6 | m6 | 1\n7 | Round 7 | n7 | m7 | 2"),
      ),
    );
    const saved = await runAo(["save", file], NO_RENDERER);
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    const xml = partOf(file, "/xl/worksheets/sheet2.xml");
    expect(refs(xml, "autoFilter")).toEqual(["A1:D7"]);
    expect([...refs(xml, "sortState"), ...refs(xml, "sortCondition")]).toEqual(sort);
  });

  it.each([
    ["off the criterion's column", "openpyxl", "openpyxl-criteria.xlsx", "B1:C6"],
    ["off the criterion's column", "LibreOffice", "libreoffice-criteria.xlsx", "B1:C6"],
    ["off a hidden row", "openpyxl", "openpyxl-criteria.xlsx", "A1:C5"],
  ])(
    "where a criterion hides rows, a move %s is refused with a range that keeps them (%s)",
    async (_, __, name, to) => {
      const file = fixture(name);
      await runAo(["open", file], NO_RENDERER);
      edit(file, "Data", filterLine("A1:C6", to));
      const saved = await runAo(["save", file], NO_RENDERER);
      const said = saved.text.split("\n").find((l) => l.includes(`# filter buttons on ${to}`));
      expect(said).toContain("rows 3 to 4, 6");
      expect(said).toContain("A1:C6");
      const xml = partOf(file, "/xl/worksheets/sheet1.xml");
      expect(refs(xml, "autoFilter")).toEqual(["A1:C6"]);
      expect(xml).toMatch(/<filterColumn colId="0"/u);
      expect(hiddenRows(xml)).toEqual(["3", "4", "6"]);
    },
  );

  it("over a table's range are refused, with a range clear of it", async () => {
    const file = fixture("openpyxl-table.xlsx");
    await runAo(["open", file], NO_RENDERER);
    edit(file, "Main", filterLine("A1:C6", "A1:G6"));
    const saved = await runAo(["save", file], NO_RENDERER);
    const said = saved.text.split("\n").find((l) => l.includes("# filter buttons on A1:G6"));
    expect(said).toContain("T1");
    expect(said).toContain("A1:D6");
    expect(refs(partOf(file, "/xl/worksheets/sheet1.xml"), "autoFilter")).toEqual(["A1:C6"]);
  });

  it("set smaller leave the rows below them alone, with no note to take them in", async () => {
    const file = fixture("openpyxl-plain.xlsx");
    await runAo(["open", file], NO_RENDERER);
    edit(file, "Plain", filterLine("A1:C6", "A1:C4"));
    const saved = await runAo(["save", file], NO_RENDERER);
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    expect(refs(partOf(file, "/xl/worksheets/sheet1.xml"), "autoFilter")).toEqual(["A1:C4"]);
    expect(saved.text).not.toMatch(/not in .*range/u);
  });

  it("set smaller in a save that fills rows below the range they had: the note names those rows only", async () => {
    const file = fixture("openpyxl-plain.xlsx");
    await runAo(["open", file], NO_RENDERER);
    edit(file, "Plain", (t) =>
      filterLine("A1:C6", "A1:C4")(
        t.replace(/^(6 \|.*)$/mu, "$1\n7 | Round 7 | n7 | 1\n8 | Round 8 | n8 | 2"),
      ),
    );
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    const said = saved.text.split("\n").find((l) => l.includes("not in"));
    expect(said).toContain("rows 7 to 8");
    expect(said).toContain("`# filter buttons on A1:C8`");
  });
});
