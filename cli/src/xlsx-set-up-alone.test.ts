// How a sheet shows and prints, typed on a line of its own in book.md, `freeze row 1`, is read on the sheet's own line,
// where a sheet of that name was made. Where the workbook has several sheets and the line names none, it is refused.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

/** A workbook of these sheets, each three oars and their lengths, laid out. */
async function oars(...names: readonly string[]): Promise<{ readonly file: string; readonly book: string }> {
  const sheets = names.map((name) => {
    const s = new XSheet(name);
    [["Oar", "Length"], ["Scull", 2.9], ["Sweep", 3.7], ["Yuloh", 4.2]].forEach((r, k) => s.line(k + 1, 1, r.map((v) => ({ v }))));
    return s;
  });
  const file = bookFile("Oars.xlsx", sheets);
  await runAo(["open", file], { PATH: "" });
  return { file, book: join(`${file}.ao`, "book.md") };
}
const save = (file: string) => runAo(["save", file], { PATH: "" });
const names = (file: string): string[] => {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return m.model.sheets.map((s) => s.name);
};

it.each([
  ["freeze row 1", /^1\. Oars · .*frozen at A2/mu],
  ["print landscape", /^1\. Oars · .*landscape/mu],
  ["- repeat row 1", /^1\. Oars · .*prints row 1 atop each page/mu],
  ["print area A1:B4", /^1\. Oars · .*prints only A1:B4/mu],
  ["freeze Oars at A2", /^1\. Oars · .*frozen at A2/mu],
  ["Oars: landscape, fit to 1 page wide", /^1\. Oars · .*one page wide.*landscape/mu],
  ["footer: Page 1 of 3", /^1\. Oars · .*footer "&CPage &P of &N"/mu],
  ["header: Oars & sculls", /^1\. Oars · .*header "&COars && sculls"/mu],
])("`%s` is on the line of the only sheet", async (line, shown) => {
  const { file, book } = await oars("Oars");
  appendFileSync(book, `${line}\n`);
  const { exit, text } = await save(file);
  expect(exit, text).toBe(0);
  expect(names(file)).toEqual(["Oars"]);
  expect(readFileSync(book, "utf8")).toMatch(shown);
  expect(text).toContain("Read on the line of Oars in book.md");
});

it("a line under a sheet's own is that sheet's", async () => {
  const { file, book } = await oars("Oars", "Spare");
  writeFileSync(book, readFileSync(book, "utf8").replace(/^(1\. Oars.*)$/mu, "$1\n   landscape"));
  const { exit, text } = await save(file);
  expect(exit, text).toBe(0);
  expect(names(file)).toEqual(["Oars", "Spare"]);
  expect(readFileSync(book, "utf8")).toMatch(/^1\. Oars · .*landscape/mu);
  expect(readFileSync(book, "utf8")).not.toMatch(/^2\. Spare.*landscape/mu);
});

it("a line that names none of several sheets is refused with where to write it", async () => {
  const { file, book } = await oars("Oars", "Spare");
  appendFileSync(book, "freeze row 1\n");
  const { exit, text } = await save(file);
  expect(exit).toBe(1);
  expect(text).toContain("it names no sheet: write ` · frozen at A2` at the end of the line of each sheet it is for");
  expect(names(file)).toEqual(["Oars", "Spare"]);
});

it.each(["Letter", "- Letter", "* Letter", "• Letter"])("`%s`, a line of another word, is a new sheet", async (line) => {
  const { file, book } = await oars("Oars");
  appendFileSync(book, `${line}\n`);
  const { exit, text } = await save(file);
  expect(exit, text).toBe(0);
  expect(names(file)).toEqual(["Oars", "Letter"]);
});
