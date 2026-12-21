// A deleted sheet's check names only what stays in the saved file because of that sheet: a kept cell whose own words
// hold a deleted cell's text ("Confirmed?" holds "Confirmed") is the kept sheet's, and is not named; a note on a kept
// cell that quotes the deleted sheet is named.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheets "Form", a funder's bid form, and "Ours", the lines it was filled from; `note`: one on Form's B4. */
function bid(note: string | null): Uint8Array {
  const form = new XSheet("Form");
  form.line(1, 1, [{ v: "Quillmere Fund: bid form" }]);
  form.line(3, 1, [{ v: "Item" }, { v: "Amount" }]);
  form.line(4, 1, [{ v: "Tents" }, { v: 410 }]);
  form.line(6, 1, [{ v: "Confirmed?" }, { v: "yes" }]);
  if (note !== null) form.notes.push({ ref: "B4", author: "Treasurer", text: note });
  const ours = new XSheet("Ours");
  ours.line(1, 1, [{ v: "Line" }, { v: "Total" }, { v: "Status" }]);
  ours.line(2, 1, [{ v: "Vostrand hire" }, { v: 410.4 }, { v: "Confirmed" }]);
  ours.line(3, 1, [{ v: "Quillmere Fund" }, { v: 410.4 }, { v: "Applying" }]);
  return writeXlsx({ title: "Bid", sheets: [form, ours], names: [], date1904: false });
}

/** The receipt's line on the deleted sheet, once Ours's line is removed from book.md and the book saved. */
async function goneLine(note: string | null): Promise<string | undefined> {
  const file = written("Bid.xlsx", bid(note));
  await runAo(["open", file], NO_RENDERER);
  const book = join(`${file}.ao`, "book.md");
  const lines = readFileSync(book, "utf8").split("\n");
  writeFileSync(book, lines.filter((l) => !/^\d+\. Ours\b/u.test(l)).join("\n"));
  const save = await runAo(["save", file], NO_RENDERER);
  return save.text.split("\n").find((l) => l.includes("Text of the deleted sheet Ours"));
}

it("names none of the kept cells whose own words hold the deleted sheet's", async () => {
  expect(await goneLine(null)).toBe(
    "- Text of the deleted sheet Ours still in the saved file: none, in any part.",
  );
});

it("names the deleted sheet's words a note on a kept cell still quotes", async () => {
  expect(await goneLine("taken from the Vostrand hire line")).toMatch(
    /^- Text of the deleted sheet Ours still in the saved file, to remove: "Vostrand hire" in \/xl\/comments\d*\.xml\.$/u,
  );
});
