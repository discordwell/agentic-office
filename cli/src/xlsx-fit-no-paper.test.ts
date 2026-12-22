// A sheet set one page wide in a book that names no paper gets a page set-up that names none either, so Excel prints
// it on the printer's own paper, A4 where A4 is the paper used: the save wrote paperSize 1, US Letter, unasked. A book
// whose other sheets name a paper gives the new set-up that one.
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
const FIRST = "/xl/worksheets/sheet1.xml" as PartName;
const SECOND = "/xl/worksheets/sheet2.xml" as PartName;

/** A sheet of barges and their loads in tons. */
function barges(name: string): XSheet {
  const s = new XSheet(name);
  s.line(1, 1, [{ v: "Barge" }, { v: "Tons" }]);
  for (let r = 2; r <= 6; r++) s.line(r, 1, [{ v: `Lighter ${r - 1}` }, { v: r * 7 }]);
  return s;
}

const partOf = (file: string, part: PartName): string => {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error("the workbook does not open");
  const xml = partXml(opened.doc, part);
  return xml?.ok === true ? xml.xml.text : "";
};

/** Sheets Wherry and Barge, neither with a page set-up, or Barge's naming A4. */
function book(a4: boolean): string {
  const sheets = [barges("Wherry"), barges("Barge")];
  const file = written(
    "Wherry.xlsx",
    writeXlsx({ title: "Wherry", sheets, names: [], date1904: false }),
  );
  if (!a4) return file;
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error("the workbook does not open");
  const text = partOf(file, SECOND).replace(/(<pageMargins[^>]*\/>)/u, '$1<pageSetup paperSize="9"/>');
  expect(text).toContain('paperSize="9"');
  const r = replaceParts(opened.doc, [{ part: SECOND, text }]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
  return file;
}

/** The page set-up a save writes on sheet `name`, set one page wide in book.md. */
async function fitted(file: string, name: string, part: PartName): Promise<string> {
  const path = join(`${file}.ao`, "book.md");
  const text = readFileSync(path, "utf8");
  const line = new RegExp(`^(\\d+\\. ${name}(?: · opens here)?)$`, "mu");
  expect(text).toMatch(line);
  writeFileSync(path, text.replace(line, "$1 · one page wide"));
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.text).not.toContain("Not written");
  return /<pageSetup[^>]*>/u.exec(partOf(file, part))?.[0] ?? "";
}

describe("a sheet set one page wide", () => {
  it("names no paper where the book names none, in this save or a later one", async () => {
    const file = book(false);
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    const first = await fitted(file, "Wherry", FIRST);
    expect(first).toContain('fitToWidth="1"');
    expect(first).not.toContain("paperSize");
    const second = await fitted(file, "Barge", SECOND);
    expect(second).toContain('fitToWidth="1"');
    expect(second).not.toContain("paperSize");
  });

  it("names the paper the book's other sheets name", async () => {
    const file = book(true);
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    expect(await fitted(file, "Wherry", FIRST)).toContain('paperSize="9"');
  });
});
