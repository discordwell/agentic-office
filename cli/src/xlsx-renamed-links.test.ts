// A sheet renamed in book.md: the links to it open it under its new name, whatever quotes either name needs, and the
// receipt names the formulas that hold its old name in quoted text, which a rename leaves as typed. The links are read
// from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet `from`, with a count, and "Contents" with a link and formulas to it, saved with `from` renamed `to`. */
async function renamed(from: string, to: string, at: string, formulas: readonly string[] = []) {
  const s = new XSheet(from);
  s.line(1, 1, [{ v: "Kelp" }, { v: 7 }]);
  const c = new XSheet("Contents");
  c.line(1, 1, [{ v: "Counts" }]);
  formulas.forEach((f, k) => c.line(k + 2, 1, [{ f, v: 7 }]));
  c.hyperlinks.push({ ref: "A1", display: "Counts", location: at });
  const file = bookFile("Shore.xlsx", [s, c]);
  await runAo(["open", file], NO_RENDERER);
  const book = join(`${file}.ao`, "book.md");
  writeFileSync(book, readFileSync(book, "utf8").replace(`1. ${from}`, `1. ${to}`));
  const r = await runAo(["save", file], NO_RENDERER);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return { text: r.text, exit: r.exit, links: m.model.sheets.flatMap((x) => x.hyperlinks.map((h) => h.target)) };
}

it.each([
  ["Tide '31", "Shore", "'Tide ''31'!A1", "Shore!A1"],
  ["Shore", "Tide '31", "Shore!A1", "'Tide ''31'!A1"],
  ["Tide '31", "Tide '32", "'Tide ''31'!B1", "'Tide ''32'!B1"],
  ["Low tide", "Q1", "Low tide!A1", "'Q1'!A1"],
])("opens the sheet %s as %s from a link to %s", async (from, to, was, now) => {
  const r = await renamed(from, to, was);
  expect(r.links).toEqual([now]);
  expect(r.exit).toBe(0);
});

it("names the formulas that hold the sheet's old name in quoted text", async () => {
  const at = `HYPERLINK("#'Low tide'!A1","Counts")`;
  const r = await renamed("Low tide", "Ebb", "'Low tide'!A1", [at, `INDIRECT("Low tide!B1")`, "'Low tide'!B1", `"a low tide!"`, `"Low tide!"`, `INDIRECT("'Low tide'!"&"B1")`]);
  expect(r.text).toContain(
    "Contents!A2, Contents!A3, Contents!A7 still name Low tide in quoted text, which a rename leaves as typed: write their formulas again with Ebb",
  );
  const other = await renamed("Low tide", "Ebb", "'Low tide'!A1", ["'Low tide'!B1"]);
  expect(other.text).not.toContain("quoted text");
});
