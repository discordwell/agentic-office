// A note whose author's name holds a line break stands on one line of a workbook's folder and of a PDF's, so that a save
// of another line writes it; the name in the file is as it was.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";
import { notedPdf, sticky } from "./testing/noted-pdf.ts";
import { addNotes } from "./testing/pdf-written.ts";

afterEach(removeCopies);

const ao = (...args: string[]) => runAo(args, { PATH: "" });

it("in a workbook", async () => {
  const s = new XSheet("Slips");
  s.line(1, 1, [{ v: "Slip" }, { v: "Length" }]);
  s.line(2, 1, [{ v: "A1" }, { v: 12 }]);
  s.notes.push({ ref: "A2", author: "Mabyn\nLusk", text: "Which one?" });
  const file = bookFile("Slips.xlsx", [s]);
  await ao("open", file);
  const sheet = join(`${file}.ao`, "sheets", "Slips.md");
  const laid = readFileSync(sheet, "utf8");
  expect(laid).toContain("note on A2 by Mabyn Lusk: Which one?");
  writeFileSync(sheet, laid.replace("B2: 12", "B2: 14"));
  const saved = await ao("save", file);
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).toContain("B2 12 → 14");
});

it("in a PDF", async () => {
  const by = String.raw`Mabyn\nLusk`;
  const page = { lines: ["The slipway opens at eight."], notes: [sticky({ y: 690, by, text: "Which one?" })] };
  const file = written("Slips.pdf", notedPdf([page]));
  await ao("open", file);
  expect(readFileSync(join(`${file}.ao`, "notes.md"), "utf8")).toMatch(/^\{\w+\} .*, by Mabyn Lusk \(read only\): Which one\?$/mu);
  addNotes(file, ['on page 1 "opens at eight": At nine in winter.']);
  const saved = await ao("save", file);
  expect(saved.exit, saved.text).toBe(0);
  expect(readFileSync(file, "latin1")).toContain(String.raw`/T (Mabyn\nLusk)`);
});
