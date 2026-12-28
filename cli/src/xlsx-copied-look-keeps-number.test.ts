// A look line that states a size format.md shows, and names no number format, gives its cells the look of a cell that
// has that size and leaves each cell the number format it has: a date, a percentage and a date with a time typed
// under it stay a date, a percentage and a time. The copied look carried its own General over them, so the saved
// cells held bare numbers (46083, 0.125) and the folder read them so, on a sheet the save adds and in an old sheet's
// new rows alike. A line that takes its number format off still leaves the cells General.
// The same holds for cells the file has: a border, bold or fill a line adds over a money total or a percentage leaves
// the cell its format and its shown value, and so does `like` of a cell that has no number format of its own. A line
// for a range the folder showed no line for adds its border, size or font to what each cell has: the cell's own fill,
// italic, colour and size stay, and so does what the folder does not show, a cell's vertical alignment and its
// unlocked state, under a line the folder showed for it too.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { COMMAND_ENV, savedByCommand } from "./testing/command.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";
import {
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";

afterEach(removeCopies);

/** Sheet "Thole": spars and their tallies, every cell in size 9, the tallies to one decimal place. */
function thole(): XSheet {
  const s = new XSheet("Thole");
  const small = { font: { size: 9 } };
  const figure = { font: { size: 9 }, numFmt: "0.0" };
  s.line(1, 1, [{ v: "Spar", s: small }, { v: "Tally", s: small }]);
  s.line(2, 1, [{ v: "Gaff", s: small }, { v: 40, s: figure }]);
  s.line(3, 1, [{ v: "Sprit", s: small }, { v: 25, s: figure }]);
  return s;
}

/** The size and number format of cell `row`, `col` of the saved file's sheet `name`. */
function lookOf(file: string, name: string, row: number, col: number): string {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const c = m.model.sheets.find((s) => s.name === name)?.cells.get(row, col);
  const k = c === undefined ? undefined : m.model.styles.classOf(c.xf);
  return `${String(k?.font.size)} · ${String(k?.numberFormat.code)}`;
}

const TYPED = ["9 · General", "9 · yyyy-mm-dd", "9 · 0.0%", "9 · yyyy-mm-dd hh:mm"];

it.each([
  ["a size alone, set as another cell's look", "A1:D2: size 9"],
  ["a size beside a word a save sets, copied from another cell", "A1:D2: bold · size 9"],
])("keeps typed dates, percentages and times on a new sheet under %s", async (_name, line) => {
  const file = bookFile("Thole.xlsx", [thole()]);
  await runAo(["open", file], COMMAND_ENV);
  const folder = `${file}.ao`;
  appendFileSync(join(folder, "book.md"), "2. Skein\n");
  writeFileSync(
    join(folder, "sheets", "Skein.md"),
    [
      "A1: Lugger",
      "B1: 2026-03-02",
      "C1: 12.5%",
      "D1: 2026-03-02 07:30",
      "A2: Yawl",
      "B2: 2026-03-03",
      "C2: 40.5%",
      "D2: 2026-03-03 18:15",
      "",
    ].join("\n"),
  );
  appendFileSync(join(folder, "format.md"), `## Skein\n${line}\n`);
  const saved = await savedByCommand(file);
  const sheet = readFileSync(join(folder, "sheets", "Skein.md"), "utf8");
  expect({
    refused: saved.text.includes("Not written"),
    first: [1, 2, 3, 4].map((col) => lookOf(file, "Skein", 1, col)),
    second: [1, 2, 3, 4].map((col) => lookOf(file, "Skein", 2, col)),
    read: ["2026-03-02", "12.5%", "2026-03-03", "40.5%"].every((v) => sheet.includes(v)),
  }).toEqual({ refused: false, first: TYPED, second: TYPED, read: true });
});

it("keeps a typed date and percentage in an old sheet's new row under a line of a size alone", async () => {
  const file = bookFile("Thole.xlsx", [thole()]);
  await runAo(["open", file], COMMAND_ENV);
  const folder = `${file}.ao`;
  appendFileSync(join(folder, "sheets", "Thole.md"), "A5: Yawl\nB5: 2026-03-02\nC5: 12.5%\n");
  appendFileSync(join(folder, "format.md"), "A5:C5: size 9\n");
  const saved = await savedByCommand(file);
  expect({
    refused: saved.text.includes("Not written"),
    row: [1, 2, 3].map((col) => lookOf(file, "Thole", 5, col)),
    said: /^- format\.md line \d+: size 9, size 9 on A5:C5 copied from A1$/mu.test(saved.text),
  }).toEqual({ refused: false, row: ["9 · General", "9 · yyyy-mm-dd", "9 · 0.0%"], said: true });
});

it("leaves the cells General where the line takes its number format off and states another size", async () => {
  const s = thole();
  s.line(5, 1, [{ v: "Reef", s: { font: { size: 14 } } }]);
  const file = bookFile("Thole.xlsx", [s]);
  await runAo(["open", file], COMMAND_ENV);
  const path = join(`${file}.ao`, "format.md");
  const was = readFileSync(path, "utf8");
  const line = was.split("\n").find((l) => l.startsWith("B2:B3: "));
  expect(line).toBe("B2:B3: number 0.0 · size 9");
  writeFileSync(path, was.replace("B2:B3: number 0.0 · size 9", "B2:B3: size 14"));
  const saved = await savedByCommand(file);
  expect({
    refused: saved.text.includes("Not written"),
    figures: [lookOf(file, "Thole", 2, 2), lookOf(file, "Thole", 3, 2)],
    said: /^- format\.md line \d+: size 14, size 14 on B2:B3 copied from A5$/mu.test(saved.text),
  }).toEqual({ refused: false, figures: ["14 · General", "14 · General"], said: true });
});

const HEAD = { font: { bold: true }, fill: "D9E1F2", border: "thin" } as const;
const MONEY = '"$"#,##0.00';

/** Sheet "Garboard": a bold, filled, bordered header, three money amounts and their money total. */
function garboard(): XSheet {
  const s = new XSheet("Garboard");
  const money = { numFmt: MONEY };
  s.line(1, 1, [{ v: "Spar", s: HEAD }, { v: "Tally", s: HEAD }]);
  s.line(2, 1, [{ v: "Strake" }, { v: 12.5, s: money }]);
  s.line(3, 1, [{ v: "Thwart" }, { v: 4.25, s: money }]);
  s.line(4, 1, [{ v: "Rowlock" }, { v: 30, s: money }]);
  s.line(5, 1, [{ v: "Batten" }, { f: "SUM(B2:B4)", v: 46.75, s: money }]);
  return s;
}

/** The number format of the saved file's cell, and the lines of the folder's format.md and sheet file after a save. */
async function afterLine(sheet: XSheet, edit: (format: string) => string) {
  const file = bookFile(`${sheet.name}.xlsx`, [sheet]);
  await runAo(["open", file], COMMAND_ENV);
  const folder = `${file}.ao`;
  const path = join(folder, "format.md");
  writeFileSync(path, edit(readFileSync(path, "utf8")));
  const saved = await savedByCommand(file);
  return {
    text: saved.text,
    code: (row: number, col: number) => lookOf(file, sheet.name, row, col).split(" · ")[1],
    format: readFileSync(path, "utf8").split("\n"),
    cells: readFileSync(join(folder, "sheets", `${sheet.name}.md`), "utf8").split("\n"),
  };
}

it.each([
  ["bold and a border on the total's row", "A5:B5: bold · border", `B5: number ${MONEY} · bold · border`],
  ["a border on the total alone", "B5: border", `B5: number ${MONEY} · border`],
])("keeps a money total's format under %s", async (_name, line, read) => {
  const r = await afterLine(garboard(), (f) => `${f}${line}\n`);
  expect({
    refused: r.text.includes("Not written"),
    code: r.code(5, 2),
    line: r.format.includes(read),
    total: r.cells.includes("5 | Batten | =SUM(B2:B4) → $46.75"),
    changed: /changed value/u.test(r.text),
  }).toEqual({ refused: false, code: MONEY, line: true, total: true, changed: false });
});

it("keeps a percentage a filled and bordered range grows over", async () => {
  const s = new XSheet("Keelson");
  const box = { fill: "FFF2CC", border: "thin" } as const;
  s.line(1, 1, [{ v: "Spar" }, { v: "Dues" }]);
  s.line(2, 1, [{ v: "Strake" }, { v: 12, s: box }]);
  s.line(3, 1, [{ v: "Thwart" }, { v: 7, s: box }]);
  s.line(4, 1, [{ v: "Rowlock" }, { v: 3, s: box }]);
  s.line(5, 1, [{ v: "Tithe" }, { v: 0.05, s: { numFmt: "0.0%" } }]);
  const r = await afterLine(s, (f) => {
    expect(f).toContain("B2:B4: fill FFF2CC · border\n");
    return f.replace("B2:B4: fill FFF2CC · border\n", "B2:B5: bold · fill FFF2CC · border\n");
  });
  expect({
    refused: r.text.includes("Not written"),
    code: r.code(5, 2),
    line: r.format.includes("B5: number 0.0% · bold · fill FFF2CC · border"),
    share: r.cells.includes("5 | Tithe | 5.0%"),
  }).toEqual({ refused: false, code: "0.0%", line: true, share: true });
});

it("keeps a money total's format under like of a cell with no number format", async () => {
  const r = await afterLine(garboard(), (f) => `${f}A5:B5: like A1\n`);
  expect({
    refused: r.text.includes("Not written"),
    code: r.code(5, 2),
    line: r.format.includes(`B5: number ${MONEY} · bold · fill D9E1F2 · border`),
    total: r.cells.includes("5 | Batten | =SUM(B2:B4) → $46.75"),
    changed: /changed value/u.test(r.text),
  }).toEqual({ refused: false, code: MONEY, line: true, total: true, changed: false });
});

it("gives the number format of a cell that has one under like of it", async () => {
  const r = await afterLine(garboard(), (f) => `${f}A5: like B2\nB1: like B2\n`);
  expect({
    refused: r.text.includes("Not written"),
    codes: [r.code(5, 1), r.code(1, 2)],
    said: r.text.split("\n").filter((l) => /^- format\.md line \d+: like B2$/u.test(l)).length,
  }).toEqual({ refused: false, codes: [MONEY, MONEY], said: 2 });
});

/** Sheet "Futtock": the header of "Garboard" over rows with looks of their own: a size, an italic, a colour, a fill. */
function futtock(): XSheet {
  const s = new XSheet("Futtock");
  const money = { numFmt: MONEY };
  const total = { numFmt: MONEY, fill: "FFF2CC", font: { italic: true, color: "C00000" } };
  s.line(1, 1, [{ v: "Spar", s: HEAD }, { v: "Tally", s: HEAD }]);
  s.line(2, 1, [{ v: "Strake" }, { v: 12.5, s: money }]);
  s.line(3, 1, [{ v: "Thwart", s: { font: { size: 14 } } }, { v: 4.25, s: money }]);
  s.line(4, 1, [{ v: "Rowlock" }, { v: 30, s: money }]);
  s.line(5, 1, [{ v: "Batten", s: { font: { italic: true } } }, { f: "SUM(B2:B4)", v: 46.75, s: total }]);
  return s;
}

it.each([
  [
    "bold and a border",
    "A5:B5: bold · border",
    ["A5: bold · italic · border", `B5: number ${MONEY} · bold · italic · color C00000 · fill FFF2CC · border`],
  ],
  [
    "a border over three rows",
    "A3:B5: border",
    [
      "A3: border · size 14",
      "A4: border",
      "A5: italic · border",
      `B3:B4: number ${MONEY} · border`,
      `B5: number ${MONEY} · italic · color C00000 · fill FFF2CC · border`,
    ],
  ],
])("leaves each cell its own fill, italic, colour and size under a new line of %s", async (_name, line, read) => {
  const r = await afterLine(futtock(), (f) => `${f}${line}\n`);
  expect({
    refused: r.text.includes("Not written"),
    lines: read.filter((l) => !r.format.includes(l)),
    total: r.cells.includes("5 | Batten | =SUM(B2:B4) → $46.75"),
  }).toEqual({ refused: false, lines: [], total: true });
});

it("keeps a date typed under a line the folder showed that comes to state another size", async () => {
  const s = thole();
  s.line(5, 1, [{ v: "Reef", s: { font: { size: 14 } } }]);
  const file = bookFile("Thole.xlsx", [s]);
  await runAo(["open", file], COMMAND_ENV);
  const folder = `${file}.ao`;
  const path = join(folder, "format.md");
  const was = readFileSync(path, "utf8");
  expect(was).toContain("\nA2:A3: size 9\n");
  writeFileSync(path, was.replace("\nA2:A3: size 9\n", "\nA2:A3: size 14\n"));
  const sheet = join(folder, "sheets", "Thole.md");
  expect(readFileSync(sheet, "utf8")).toContain("\nA3: Sprit\n");
  writeFileSync(sheet, readFileSync(sheet, "utf8").replace("\nA3: Sprit\n", "\nA3: 2026-03-02\n"));
  const saved = await savedByCommand(file);
  expect({
    refused: saved.text.includes("Not written"),
    cells: [lookOf(file, "Thole", 2, 1), lookOf(file, "Thole", 3, 1)],
    said: /^- format\.md line \d+: size 14, size 14 on A2:A3 copied from A5$/mu.test(saved.text),
  }).toEqual({ refused: false, cells: ["14 · General", "14 · yyyy-mm-dd"], said: true });
});

const STYLES = "/xl/styles.xml" as PartName;
const FIRST = "/xl/worksheets/sheet1.xml" as PartName;

/** The text of a part of a workbook's bytes. */
function partOf(bytes: Uint8Array, part: PartName): string {
  const o = openPackage(bytes, DEFAULT_LIMITS, ["spreadsheet"]);
  const x = o.ok ? partXml(o.doc, part) : undefined;
  if (x === undefined || !x.ok) throw new Error(`${part} does not read`);
  return x.xml.text;
}

/** The cell formats of a styles part, and the index of the one the first sheet's cell `ref` has. */
function formatOf(bytes: Uint8Array, ref: string): { readonly xfs: string[]; readonly at: number } {
  const cells = /<cellXfs[^>]*>(.*?)<\/cellXfs>/su.exec(partOf(bytes, STYLES))?.[1] ?? "";
  const xfs = cells.match(/<xf\b[^>]*?(?:\/>|>.*?<\/xf>)/gsu) ?? [];
  const s = new RegExp(`<c r="${ref}"[^>]*? s="(\\d+)"`, "u").exec(partOf(bytes, FIRST))?.[1];
  return { xfs, at: Number(s ?? "0") };
}

/** The workbook with the format of the first sheet's cell `ref` centred top to bottom and unlocked. */
function centredUnlocked(bytes: Uint8Array, ref: string): Uint8Array {
  const { xfs, at } = formatOf(bytes, ref);
  const was = xfs[at] ?? "";
  const open = was.replace(/\/?>.*$/su, "").replace(/ apply(?:Alignment|Protection)="\d"/gu, "");
  const next = `${open} applyAlignment="1" applyProtection="1"><alignment vertical="center"/><protection locked="0"/></xf>`;
  const o = openPackage(bytes, DEFAULT_LIMITS, ["spreadsheet"]);
  if (!o.ok || was === "" || /<alignment|<protection/u.test(was)) throw new Error("the format is not a plain one");
  const text = partOf(bytes, STYLES);
  // The format is added at the end and the cell pointed at it, so no other cell takes it.
  const styles = text.replace(/<cellXfs count="(\d+)"([^>]*)>(.*?)<\/cellXfs>/su, (_m, n, rest, body) =>
    `<cellXfs count="${Number(n) + 1}"${rest}>${body}${next}</cellXfs>`,
  );
  const sheet = partOf(bytes, FIRST).replace(
    new RegExp(`(<c r="${ref}"[^>]*? s=")\\d+"`, "u"),
    `$1${xfs.length}"`,
  );
  const r = replaceParts(o.doc, [
    { part: STYLES, text: styles },
    { part: FIRST, text: sheet },
  ]);
  if (!r.ok) throw new Error("the parts were not replaced");
  return savePackage(r.doc);
}

it("leaves a cell its vertical alignment and unlocked state under a border added to the line the folder showed", async () => {
  const s = new XSheet("Carling");
  const share = { numFmt: "0.0%" };
  s.line(1, 1, [{ v: "Spar" }, { v: "Dues" }, { v: "Rove" }, { v: "Tithe" }]);
  s.line(2, 1, [
    { v: "Strake" },
    { v: 0.05, s: share },
    { v: "Thwart" },
    { v: 0.25, s: { ...share, border: "thin" } },
  ]);
  const file = bookFile("Carling.xlsx", [s]);
  writeFileSync(file, centredUnlocked(new Uint8Array(readFileSync(file)), "B2"));
  await runAo(["open", file], COMMAND_ENV);
  const path = join(`${file}.ao`, "format.md");
  const was = readFileSync(path, "utf8");
  expect(was).toContain("\nB2: number 0.0% · vertical center\n");
  expect(was).toContain("\nD2: number 0.0% · border\n");
  writeFileSync(path, was.replace("\nB2: number 0.0% · vertical center\n", "\nB2: number 0.0% · border · vertical center\n"));
  const saved = await savedByCommand(file);
  const { xfs, at } = formatOf(new Uint8Array(readFileSync(file)), "B2");
  const xf = xfs[at] ?? "";
  expect({
    refused: saved.text.includes("Not written"),
    centred: /<alignment[^>]* vertical="center"/u.test(xf),
    unlocked: /<protection[^>]* locked="0"/u.test(xf),
    border: /borderId="[1-9]/u.test(xf),
    look: lookOf(file, "Carling", 2, 2),
  }).toEqual({ refused: false, centred: true, unlocked: true, border: true, look: "11 · 0.0%" });
});
