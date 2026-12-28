// A sheet with two tables one under the other prints the second one's rows under its own heading. Where the second
// breaks across pages, the row the sheet repeats atop each page is the first one's heading, so the save and the look
// name the rows that print under it and the words that print each under its own. The set-up the save itself gives a
// sheet repeats the heading of the table that runs past a page.
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawing } from "./testing/toc.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

const NO_RENDERER = { PATH: "" };
const dirs: string[] = [];
afterEach(() => {
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});

const bookPath = (file: string): string => join(`${file}.ao`, "book.md");

interface Shape {
  /** Days under the first heading, which is row 3, and slipways under the second. */
  readonly days?: number;
  readonly slips?: number;
  /** Empty rows between the two. */
  readonly gap?: number;
  /** The second heading's words. */
  readonly heads?: readonly string[];
}

/** The lines of a list of days in A3:D31 and, under a title of its own, one of slipways in A34:D42. */
function rows({ days = 28, slips = 8, gap = 1, heads = ["Slipway", "Caulking", "Planking", "Tallow"] }: Shape): string {
  const at = 3 + days + gap + 1;
  return [
    "A1: Hulls seen",
    "3 | Day | Skiffs | Barges | Punts",
    ...Array.from({ length: days }, (_, k) => `${4 + k} | Day ${k + 1} | ${k + 4} | ${k + 6} | ${k % 5}`),
    `A${at}: Costs by slipway`,
    `${at + 1} | ${heads.join(" | ")}`,
    ...Array.from({ length: slips }, (_, k) => `${at + 2 + k} | Slipway ${k + 1} | ${100 + k} | ${200 + k} | ${300 + k}`),
    "",
  ].join("\n");
}

const SETUP = "A4 · landscape · one page wide · margins 0.5 in";

/** A saved workbook of those lists, the sheet's line in book.md with `words`; its receipt with it. */
async function book(words: string, shape: Shape = {}): Promise<{ file: string; text: string }> {
  const dir = mkdtempSync(join(tmpdir(), "ao-test-"));
  dirs.push(dir);
  const file = join(dir, "Hulls.xlsx");
  await runAo(["new", file], NO_RENDERER);
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), rows(shape));
  if (words !== "") setLine(file, words);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit, r.text).toBe(0);
  return { file, text: r.text };
}

function setLine(file: string, words: string): void {
  writeFileSync(bookPath(file), readFileSync(bookPath(file), "utf8").replace(/^1\. .*$/mu, `1. Sheet1 · ${words}`));
}

const FAULT = /Sheet1 prints rows of the table in A34:D42 \(page 2, from about row 3[5-9]\) under row 3, the heading of another table: /u;
const WAY =
  "` · prints only A1:D31, A33:D42` in place of ` · prints row 3 atop each page` on its line in book.md prints each table under its own heading";

it("the save names the rows that print under another table's heading, once, and the words that mend it", async () => {
  const { file, text } = await book(`frozen at A4 · prints row 3 atop each page · ${SETUP}`);
  expect(text).toMatch(FAULT);
  expect(text).toContain(`the heading of another table: ${WAY}`);
  expect(text.split("the heading of another table").length).toBe(2);
  setLine(file, `frozen at A4 · prints only A1:D31, A33:D42 · ${SETUP}`);
  const again = await runAo(["save", file], NO_RENDERER);
  expect(again.exit, again.text).toBe(0);
  expect(again.text).not.toMatch(/heading|shows its header/u);
  expect(again.text).toContain("prints about 1 page wide and 2 tall");
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  expect(m.model.sheets[0]?.print).toMatchObject({ titleRows: null, page: { area: "A1:D31, A33:D42" } });
});

it("the look names them as well", async () => {
  const { file } = await book(`prints row 3 atop each page · ${SETUP}`);
  const r = await runAo(["look", file], drawing([["Hulls seen"], ["Slipway"]]));
  expect(r.exit, r.text).toBe(0);
  expect(r.text).toMatch(FAULT);
  expect(r.text).toContain(`the heading of another table: ${WAY}`);
});

it("the save's own set-up repeats the heading of the table that runs past the page", async () => {
  const { file, text } = await book("", { days: 30, slips: 40 });
  expect(readFileSync(bookPath(file), "utf8")).toContain("prints row 36 atop each page");
  expect(text).not.toContain("of another table");
});

it("the save's own set-up repeats no heading over a page that holds another table whole", async () => {
  const { file } = await book("", { gap: 20 });
  expect(readFileSync(bookPath(file), "utf8")).not.toContain("atop each page");
});

it("a set-up that names no rows takes no heading over another table either", async () => {
  const { file, text } = await book(`prints only A1:D31, A33:D42 · ${SETUP}`);
  expect(readFileSync(bookPath(file), "utf8")).not.toContain("atop each page");
  expect(text).toContain("prints about 1 page wide and 2 tall");
});

it("a first table longer than a page keeps its heading on each; rows past a page in some programs alone may print so", async () => {
  const { text } = await book(`prints row 3 atop each page · ${SETUP}`, { days: 50, slips: 14 });
  expect(text).toMatch(
    /Sheet1 may print rows of the table in A56:D70 \(page 3, from about row \d+\) under row 3, the heading of another table: ` · prints only A1:D53, A55:D70` on its line in book\.md starts that table on a page of its own, with its own heading over its rows below row 3; on a sheet of its own it prints without row 3/u,
  );
});

it("a second table longer than a page has its own heading repeated in place of the first one's", async () => {
  const { text } = await book(`prints row 3 atop each page · ${SETUP}`, { slips: 60 });
  expect(text).toMatch(/A34:D94 \(pages 2 and 3, from about row 3[5-9]\) under row 3, the heading of another table: /u);
  expect(text).toContain(
    "` · prints row 34 atop each page` in place of ` · prints row 3 atop each page` on its line in book.md prints their own heading over them",
  );
});

it("two tables longer than a page are to have a sheet each", async () => {
  const { text } = await book(`prints row 3 atop each page · ${SETUP}`, { days: 50, slips: 60 });
  expect(text).toContain(
    "the heading of another table: on a sheet of its own, whose line in book.md repeats its heading, it prints under that",
  );
});

it.each([
  ["a second table on one page", { days: 10 }],
  ["a second table that starts on the second page", { days: 40 }],
  ["a second table with the first one's heading", { heads: ["Day", "Skiffs", "Barges", "Punts"] }],
])("nothing is said of %s", async (_, shape) => {
  const { text } = await book(`prints row 3 atop each page · ${SETUP}`, shape);
  expect(text).not.toContain("of another table");
});
