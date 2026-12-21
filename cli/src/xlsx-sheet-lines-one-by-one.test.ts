// book.md's sheet lines are written or refused one by one. A line no sheet can take (a name with a character a sheet
// name cannot hold, a name another line has) is refused alone, with its own reason: the rename and the added sheet
// beside it are written, where the save refused every sheet line with the one line's reason and wrote the renamed
// sheet's cells into the sheet under its old name. A new sheet whose line says `· hidden` is added hidden, where it
// was added shown with no word.
import { readFileSync, renameSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** The saved workbook's sheets in tab order, each `name` or `name hidden`. */
function sheetsOf(file: string): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error("the workbook does not open");
  const xml = partXml(opened.doc, "/xl/workbook.xml" as PartName);
  const text = xml?.ok === true ? xml.xml.text : "";
  return [...text.matchAll(/<sheet name="([^"]*)"[^>]*?( state="hidden")?\/>/gu)].map(
    (m) => `${m[1] ?? ""}${m[2] === undefined ? "" : " hidden"}`,
  );
}

/** A new workbook whose one sheet book.md renames to Grist, with a second sheet Chaff added and `more` lines after. */
async function renamedAndAdded(more: readonly string[]): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Quern.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const folder = `${file}.ao`;
  const book = join(folder, "book.md");
  const lines = readFileSync(book, "utf8").replace(/^1\. Sheet1/mu, "1. Grist").trimEnd();
  writeFileSync(book, `${[lines, "2. Chaff", ...more].join("\n")}\n`);
  renameSync(join(folder, "sheets/Sheet1.md"), join(folder, "sheets/Grist.md"));
  writeFileSync(join(folder, "sheets/Grist.md"), "1 | Bran | Husk\n2 | Fine | 9\n");
  writeFileSync(join(folder, "sheets/Chaff.md"), "A1: Sweepings\n");
  return file;
}

it("refuses a stray line of book.md alone and writes the rename and the new sheet beside it", async () => {
  const file = await renamedAndAdded(["</tally>"]);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.text).toMatch(
    /book\.md line 4[^\n]*: not written, since "<\/tally>" cannot name a sheet/u,
  );
  expect(saved.text).not.toMatch(/1\. Grist: not written/u);
  expect(saved.text).not.toMatch(/Chaff added: not written/u);
  expect(saved.text).not.toMatch(/no sheet Chaff/u);
  expect(sheetsOf(file)).toEqual(["Grist", "Chaff"]);
});

it("refuses the second of two lines of one name and writes the first", async () => {
  const file = await renamedAndAdded(["3. Chaff"]);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.text).not.toMatch(/Not saved/u);
  expect(saved.text).toMatch(
    /book\.md line 4[^\n]*: not written, since "Chaff" cannot name a sheet \(taken\)/u,
  );
  expect(saved.text).not.toMatch(/book\.md line 3[^\n]*: not written/u);
  expect(saved.text).not.toMatch(/1\. Grist: not written/u);
  expect(sheetsOf(file)).toEqual(["Grist", "Chaff"]);
});

it("adds a new sheet hidden when its line says so", async () => {
  const file = await renamedAndAdded(["3. Siftings · hidden"]);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  expect(sheetsOf(file)).toEqual(["Grist", "Chaff", "Siftings hidden"]);
  expect(readFileSync(join(`${file}.ao`, "book.md"), "utf8")).toMatch(/^3\. Siftings · hidden/mu);
});

it("hides a renamed sheet and refuses the hide of the last sheet shown, for its own reason", async () => {
  const file = await renamedAndAdded([]);
  const book = join(`${file}.ao`, "book.md");
  writeFileSync(book, readFileSync(book, "utf8").replace(/^(\d\. (?:Grist|Chaff))$/gmu, "$1 · hidden"));
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.text).toMatch(/book\.md line 3[^\n]*: not written, since Chaff is the last sheet shown/u);
  expect(saved.text).not.toMatch(/no sheet Grist/u);
  expect(sheetsOf(file)).toEqual(["Grist hidden", "Chaff"]);
});
