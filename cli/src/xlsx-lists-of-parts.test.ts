// The lists in a workbook's parts that a save adds to: a sheet's tables, its drawing's charts and the workbook's names.
// Each is written once, however many entries a save adds, and one that stands empty, as openpyxl and Google Sheets
// leave <definedNames/> and <xdr:wsDr/>, takes them as one with entries does.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { replaceParts, savePackage } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { packageOf, textOf } from "./testing/parts-read.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const SHEET = "/xl/worksheets/sheet1.xml" as PartName;
const DRAWING = "/xl/drawings/drawing1.xml" as PartName;
const BALES = 'chart: column "Bales" · at J2:P12 · categories A2:A3 · series B2:B3 named B1';
const HOURS = 'chart: line "Hours" · at J14:P24 · categories E2:E3 · series F2:F3 named F1';

/** Two lists side by side on the sheet Store. */
function lists(): string {
  const s = new XSheet("Store");
  s.line(1, 1, ["Crop", "Bales"].map((v) => ({ v })));
  s.line(2, 1, [{ v: "Oats" }, { v: 7 }]);
  s.line(3, 1, [{ v: "Rye" }, { v: 2 }]);
  s.line(1, 5, ["Name", "Hours"].map((v) => ({ v })));
  s.line(2, 5, [{ v: "Quince" }, { v: 4 }]);
  s.line(3, 5, [{ v: "Medlar" }, { v: 6 }]);
  return bookFile("Store.xlsx", [s]);
}

/** The file saved with `lines` added at the end of the folder's `path`. */
async function saved(file: string, path: string, ...lines: readonly string[]): Promise<void> {
  await runAo(["open", file, "--fresh"], NO_RENDERER);
  const at = join(`${file}.ao`, path);
  const text = readFileSync(at, "utf8").trimEnd().replace(/\n\(no charts\)$/u, "\n## Store");
  writeFileSync(at, `${text}\n${lines.join("\n")}\n`);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit, r.text).toBe(0);
}

/** The file with one of its parts through `edit`. */
function rewritten(file: string, part: PartName, edit: (xml: string) => string): void {
  const was = textOf(packageOf(file), part);
  const now = edit(was);
  expect(now).not.toBe(was);
  const r = replaceParts(packageOf(file), [{ part, text: now }]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
}

const tagsOf = (file: string, part: string, local: string): string[] =>
  textOf(packageOf(file), part).match(new RegExp(`<(?:\\w+:)?${local}\\b[^>]*>`, "gu")) ?? [];
const idsOf = (file: string): (string | undefined)[] =>
  tagsOf(file, DRAWING, "cNvPr").map((tag) => / id="(\d+)"/u.exec(tag)?.[1]);

describe("a sheet's list of tables", () => {
  const both = ["A1:B3: table Bales", "E1:F3: table Hours"];

  it("is one for the two tables of a save", async () => {
    const file = lists();
    await saved(file, "format.md", ...both);
    expect(tagsOf(file, SHEET, "tableParts")).toEqual(['<tableParts count="2">']);
    expect(tagsOf(file, SHEET, "tablePart")).toHaveLength(2);
  });

  it("takes them where it stands empty", async () => {
    const file = lists();
    rewritten(file, SHEET, (xml) => xml.replace("</worksheet>", '<tableParts count="0"/></worksheet>'));
    await saved(file, "format.md", ...both);
    expect(tagsOf(file, SHEET, "tableParts")).toEqual(['<tableParts count="2">']);
    expect(tagsOf(file, SHEET, "tablePart")).toHaveLength(2);
  });
});

describe("a sheet's drawing", () => {
  it("numbers each chart a save adds to it apart", async () => {
    const file = lists();
    await saved(file, "charts.md", BALES);
    await saved(file, "charts.md", HOURS, HOURS.replaceAll("14:", "26:").replace("P24", "P36"));
    expect(idsOf(file)).toHaveLength(3);
    expect(new Set(idsOf(file)).size).toBe(3);
  });

  it("takes them where it stands empty", async () => {
    const file = lists();
    await saved(file, "charts.md", BALES);
    rewritten(file, DRAWING, (xml) => xml.replace(/(<xdr:wsDr[^>]*)>[\s\S]*$/u, "$1/>"));
    await saved(file, "charts.md", BALES, HOURS);
    expect(new Set(idsOf(file)).size).toBe(2);
    const shown = readFileSync(join(`${file}.ao`, "charts.md"), "utf8");
    expect(shown.match(/^chart \d: \w+ "\w+"/gmu)).toEqual(['chart 1: column "Bales"', 'chart 2: line "Hours"']);
  });
});

it("a workbook openpyxl wrote takes rows that repeat and cells that print", async () => {
  const file = copied(join(import.meta.dirname, "testing", "openpyxl-note.xlsx"), "Crates.xlsx");
  await runAo(["open", file], NO_RENDERER);
  const at = join(`${file}.ao`, "book.md");
  writeFileSync(
    at,
    readFileSync(at, "utf8").replace(/^1\. Crates/mu, "$& · prints row 1 atop each page · prints only A1:B9"),
  );
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit, r.text).toBe(0);
  expect(textOf(packageOf(file), "/xl/workbook.xml")).toMatch(
    /<definedNames>(?:<definedName [^>]*>Crates![^<]*<\/definedName>){2}<\/definedNames>/u,
  );
  expect(readFileSync(at, "utf8")).toMatch(/^1\. Crates .*prints row 1 atop each page .*prints only A1:B9/mu);
});
