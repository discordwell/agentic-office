// A shown word a look line adds (a border, a size) is copied from a cell that has that word, whatever else the line
// or that cell shows, and only the parts the line adds are copied. A header line `bold · size 14` that gained
// `border` was refused, "no cell of the workbook has the whole look asked for", though two cells had a border: one
// cell had to show every shown word of the line. And a line `top border · size 12` over a total with a top line of its
// own leaves that line, though the cell its size is copied from has a box.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { COMMAND_ENV, savedByCommand } from "./testing/command.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";

afterEach(removeCopies);

/**
 * Sheet "Carvel": a header in bold size 14, five money rows, a total under a top line, and to the side a boxed cell
 * in size 12 where `boxed` is set, else a cell in size 12 with no border and a boxed one of the size of the rest.
 */
function carvel(boxed: boolean): XSheet {
  const s = new XSheet("Carvel");
  const head = { font: { bold: true, size: 14 } };
  const money = { numFmt: '"$"#,##0.00' };
  s.line(1, 1, [
    { v: "Spar", s: head },
    { v: "Tally", s: head },
  ]);
  ["Rove", "Tithe", "Thole"].forEach((name, k) =>
    s.line(k + 2, 1, [{ v: name }, { v: 10.5 * (k + 1), s: money }]),
  );
  s.line(5, 1, [{ v: "All", s: { border: "top" } }]);
  s.put(5, 2, { f: "SUM(B2:B4)", v: 63, s: { ...money, border: "top" } });
  s.line(2, 4, [{ v: "Hance", s: { font: { size: 12 }, ...(boxed ? { border: "thin" as const } : {}) } }]);
  if (!boxed) s.line(3, 4, [{ v: "Futtock", s: { border: "thin" } }]);
  s.line(7, 1, [{ v: "Scupper" }]);
  return s;
}

const STYLES = "/xl/styles.xml" as PartName;
const FIRST = "/xl/worksheets/sheet1.xml" as PartName;

/** The text of a part of a workbook's bytes. */
function partOf(bytes: Uint8Array, part: PartName): string {
  const o = openPackage(bytes, DEFAULT_LIMITS, ["spreadsheet"]);
  const x = o.ok ? partXml(o.doc, part) : undefined;
  if (x === undefined || !x.ok) throw new Error(`${part} does not read`);
  return x.xml.text;
}

/** The size of cell `at` of the saved file's first sheet, whether it is bold, and the sides of it that have a line. */
function lookOf(file: string, at: string): string {
  const bytes = new Uint8Array(readFileSync(file));
  const m = modelOf(bytes);
  if (typeof m === "string") throw new Error(m);
  const [, col = "A", row = "0"] = /^([A-Z])(\d+)$/u.exec(at) ?? [];
  const c = m.model.sheets[0]?.cells.get(Number(row), col.charCodeAt(0) - 64);
  const k = c === undefined ? undefined : m.model.styles.classOf(c.xf);
  const styles = partOf(bytes, STYLES);
  const xfs = /<cellXfs[^>]*>(.*?)<\/cellXfs>/su.exec(styles)?.[1]?.match(/<xf\b[^>]*?(?:\/>|>.*?<\/xf>)/gsu) ?? [];
  const s = new RegExp(`<c r="${at}"[^>]*? s="(\\d+)"`, "u").exec(partOf(bytes, FIRST))?.[1];
  const id = Number(/ borderId="(\d+)"/u.exec(xfs[Number(s ?? "0")] ?? "")?.[1] ?? "0");
  const border = /<borders[^>]*>(.*?)<\/borders>/su.exec(styles)?.[1]?.match(/<border\b.*?<\/border>/gsu)?.[id] ?? "";
  const sides = ["left", "right", "top", "bottom"].filter((side) => new RegExp(`<${side} style=`, "u").test(border));
  return `${String(k?.font.size ?? 11)} · ${k?.font.bold === true ? "bold" : "regular"} · ${sides.join(" ") || "no lines"}`;
}

async function edited(boxed: boolean, change: (format: string) => string): Promise<{ file: string; text: string; exit: number | null }> {
  const file = bookFile("Carvel.xlsx", [carvel(boxed)]);
  await runAo(["open", file], COMMAND_ENV);
  const path = join(`${file}.ao`, "format.md");
  writeFileSync(path, change(readFileSync(path, "utf8")));
  return { file, ...(await savedByCommand(file)) };
}

it("gives a line the folder showed the border it gains from a cell whose other shown words differ", async () => {
  const s = await edited(true, (format) => {
    expect(format).toContain("\nA1:B1: bold · size 14\n");
    return format.replace("\nA1:B1: bold · size 14\n", "\nA1:B1: bold · border · size 14\n");
  });
  expect(s.text).toMatch(/bold · border · size 14, border on A1:B1 copied from D2$/mu);
  expect({ exit: s.exit, a1: lookOf(s.file, "A1"), b1: lookOf(s.file, "B1") }).toEqual({
    exit: 0,
    a1: "14 · bold · left right top bottom",
    b1: "14 · bold · left right top bottom",
  });
});

it("leaves a total its own top line under a new line that repeats top border and adds a size", async () => {
  const s = await edited(true, (format) => `${format}A5:B5: top border · size 12\n`);
  expect(s.text).toMatch(/top border · size 12, size 12 on A5:B5 copied from D2$/mu);
  expect({ a5: lookOf(s.file, "A5"), b5: lookOf(s.file, "B5") }).toEqual({
    a5: "12 · regular · top",
    b5: "12 · regular · top",
  });
});

it("copies two words no one cell has together from a cell each, and names both", async () => {
  const s = await edited(false, (format) => `${format}A7: border · size 12\n`);
  expect(s.text).toMatch(/border · size 12, border on A7 copied from D3; .*size 12 on A7 copied from D2$/mu);
  expect({ exit: s.exit, a7: lookOf(s.file, "A7") }).toEqual({ exit: 0, a7: "12 · regular · left right top bottom" });
});

it("says of an alignment no cell has that none has it to copy", async () => {
  const s = await edited(true, (format) => `${format}A7: align justify\n`);
  expect(s.text).toContain(
    'A7: align justify: "align justify" is shown, and a save does not set it: no cell of the workbook has it for a save to copy, so no line does',
  );
  expect(lookOf(s.file, "A7")).toBe("11 · regular · no lines");
});
