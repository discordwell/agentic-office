// The folder writes a no-break space ⍽, a line break ↵ and a tab ⇥, and a save turns each back into the character it
// stands for wherever it writes words: a chart's categories and series sent whole, a section's name, a row moved by the
// words of its first cell. No part of the file, a chart's own workbook among them, ever holds the signs.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, packageParts, partBytes, partXml } from "@agentic-office/service/core";
import { afterEach, describe, expect, it } from "vitest";
import { chartXmlOf } from "./testing/chart-xml.ts";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { rowsPut } from "./testing/state-table.ts";

afterEach(removeCopies);

const NB = "\u00a0";

/** Every text of the package's parts and of the workbooks inside it that holds one of the folder's signs. */
function signsIn(bytes: Uint8Array, kind: "presentation" | "spreadsheet" = "presentation"): string[] {
  const opened = openPackage(bytes, DEFAULT_LIMITS, [kind]);
  if (!opened.ok) throw new Error(opened.refusal.reason);
  return packageParts(opened.doc).flatMap(({ name }) => {
    if (name.endsWith(".xlsx")) {
      const book = partBytes(opened.doc, name);
      return book?.ok === true ? signsIn(book.bytes, "spreadsheet") : [];
    }
    const xml = partXml(opened.doc, name);
    return xml?.ok === true ? [...xml.xml.text.matchAll(/[^<>]*[⍽↵⇥][^<>]*/gu)].map((m) => `${name}: ${m[0]}`) : [];
  });
}

const signs = (file: string): string[] => signsIn(new Uint8Array(readFileSync(file)));

/** A new deck whose second slide holds these lines under its title. */
async function deckWith(...lines: string[]): Promise<string> {
  const file = written("Gannets.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const slide = ['# slide · layout "Title and Content"', "title: Counts by month", ...lines, ""];
  writeFileSync(join(`${file}.ao`, "slides/02.md"), slide.join("\n"));
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

function put(file: string, from: string | RegExp, to: string): void {
  const path = slidePath(file, 2);
  const text = readFileSync(path, "utf8");
  expect(text.replace(from, to)).not.toBe(text);
  writeFileSync(path, text.replace(from, to));
}

async function saved(file: string): Promise<string> {
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  return s.text;
}

const CHART = ["content: chart column", "  categories: bay⍽two · cape · holm⍽3↵low", '  series "grey⍽tern": 4 · 7 · 9', '  series "skua↵old": 2 · 5 · 6'];

describe("a chart whose names hold a no-break space or a line break", () => {
  it("keeps them in every other category when one is added", async () => {
    const file = await deckWith(...CHART);
    put(file, "↵low", "↵low · voe");
    put(file, ": 4 · 7 · 9", ": 4 · 7 · 9 · 3");
    put(file, ": 2 · 5 · 6", ": 2 · 5 · 6 · 1");
    expect(await saved(file)).toContain("categories set to bay⍽two · cape · holm⍽3↵low · voe; ");
    expect(signs(file)).toEqual([]);
    for (const name of [`bay${NB}two`, `holm${NB}3\nlow`, `grey${NB}tern`, "skua\nold"])
      expect(chartXmlOf(file)).toContain(`<c:v>${name}</c:v>`);
    expect(chartXmlOf(file).match(/<c:ser>/gu)).toHaveLength(2);
  });

  it("colours a series of such a name, and says it is written", async () => {
    const file = await deckWith(...CHART);
    put(file, /^( {2}series "grey⍽tern".*colour) \w+$/mu, "$1 accent3");
    put(file, /^( {2}series "skua↵old".*colour) \w+$/mu, "$1 accent5");
    expect(await saved(file)).not.toContain("Not written");
    expect(chartXmlOf(file)).toMatch(/accent3.*accent5/su);
  });
});

it("writes a section's name with the characters its signs stand for, and shows them again", async () => {
  const file = await deckWith("content: Two boats");
  put(file, /^(# .*)$/mu, '$1 · section "Dock⍽4"');
  await saved(file);
  expect(readFileSync(slidePath(file, 2), "utf8")).toContain('section "Dock⍽4"');
  put(file, "Dock⍽4", "Dock⍽5");
  await saved(file);
  expect(signs(file)).toEqual([]);
});

it("moves a table's row whose first cell is bold and holds a no-break space", async () => {
  const file = await deckWith("content:", "  table", "  | ref | load |", "  | **bay⍽2** | 5⍽kg |", "  | cape⍽3 | 6⍽kg |");
  let row = "";
  rowsPut(file, 2, /bay⍽2/u, (l) => {
    row = l;
    return [];
  });
  rowsPut(file, 2, /cape⍽3/u, (l) => [l, row]);
  expect(await saved(file)).toMatch(/row moved after the row of "cape⍽3"/u);
  expect(signs(file)).toEqual([]);
});
