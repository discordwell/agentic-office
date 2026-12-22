// A table cell's words typed in more paragraphs than it has, or in fewer, ` ¶ ` between them on its line: the ones that
// stay are left as they are, a new one takes the look of the one it stands beside, and one taken off the line goes. A
// new row's and a new table's cells take paragraphs so too, where the ¶ stood on the slide as a letter.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A deck whose slide 2 holds a table at 14 pt, its second row's words in a colour of their own. */
async function herbs(name: string, cell: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  writeFileSync(
    join(`${file}.ao`, "slides", "01a.md"),
    [
      '# slide · layout "Title Only"',
      "title: Herb rows",
      "table · x 1.00 y 2.50 w 8.00 h 2.00 · text 14 pt · cell text row 2 A03050",
      "  | Herb | Where |",
      `  | Lovage | ${cell} |`,
      "  | Betony | Bank |",
      "",
    ].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

/** The XML of each paragraph of slide 2's cell in row `r` and column `c`, from 0. */
function parasIn(file: string, r: number, c: number): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide2.xml") : null;
  const xml = read?.ok === true ? read.xml.text : "";
  const row = [...xml.matchAll(/<a:tr\b.*?<\/a:tr>/gsu)][r]?.[0] ?? "";
  const cell = [...row.matchAll(/<a:tc\b.*?<\/a:tc>/gsu)][c]?.[0] ?? "";
  return [...cell.matchAll(/<a:p>.*?<\/a:p>/gsu)].map((m) => m[0]);
}

const wordsOf = (p: string): string => [...p.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((m) => m[1]).join("");
const lovage = (file: string, from: string, to: string): void =>
  edit(file, 2, /^ {2}\| \{[a-z0-9]+\} Lovage /u, (l) => l.replace(from, to));

it("writes a second paragraph in the look of the first, which stays as it was", async () => {
  const file = await herbs("Lovage beds.pptx", "Bank");
  const [had] = parasIn(file, 1, 1);
  lovage(file, " Bank |", " Bank ¶ Ditch |");
  const s = await ao("save", file);
  expect(s.exit).toBe(0);
  expect(s.text).toMatch(/\}: "Bank" → "Bank ¶ Ditch"$/mu);
  const now = parasIn(file, 1, 1);
  expect(now[0]).toBe(had);
  const run = (p = ""): string => /<a:r>.*<\/a:r>/su.exec(p)?.[0] ?? "";
  expect(run(now[1])).toBe(run(had).replace("Bank", "Ditch"));
  expect(await reread(file, 2)).toMatch(/^ {2}\| \{[a-z0-9]+\} Lovage \| \{[a-z0-9]+\} Bank ¶ Ditch \|$/mu);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});

it("takes away the paragraph the line leaves out, and writes one between beside one reworded", async () => {
  const file = await herbs("Lovage moved.pptx", "Bank ¶ Ditch ¶ Wall");
  expect(parasIn(file, 1, 1).map(wordsOf)).toEqual(["Bank", "Ditch", "Wall"]);
  const [bank, , wall] = parasIn(file, 1, 1);
  lovage(file, " Bank ¶ Ditch ¶ Wall |", " Bank ¶ Wall |");
  expect((await ao("save", file)).exit).toBe(0);
  expect(parasIn(file, 1, 1)).toEqual([bank, wall]);
  lovage(file, " Bank ¶ Wall |", " North bank ¶ **Gate** ¶ Wall |");
  expect((await ao("save", file)).exit).toBe(0);
  expect(parasIn(file, 1, 1).map(wordsOf)).toEqual(["North bank", "Gate", "Wall"]);
  expect(await reread(file, 2)).toContain(" North bank ¶ **Gate** ¶ Wall |");
  lovage(file, " North bank ¶ **Gate** ¶ Wall |", " Wall |");
  expect((await ao("save", file)).exit).toBe(0);
  expect(parasIn(file, 1, 1)).toEqual([wall]);
});

it("fills an empty cell with paragraphs", async () => {
  const file = await herbs("Lovage none.pptx", "");
  edit(file, 2, /^ {2}\| \{[a-z0-9]+\} Lovage /u, (l) => l.replace(/\} +\|$/u, "} Bank ¶ Ditch |"));
  expect((await ao("save", file)).exit).toBe(0);
  expect(parasIn(file, 1, 1).map(wordsOf)).toEqual(["Bank", "Ditch"]);
});

it("writes a new row's cell in paragraphs, and an escaped ¶ as that letter", async () => {
  const file = await herbs("Lovage row.pptx", "Bank");
  edit(file, 2, /^ {2}\| \{[a-z0-9]+\} Betony /u, (l) => `${l}\n  | Campion | Bank ¶ Ditch |\n  | Medlar | Bank \\¶ Ditch |`);
  expect((await ao("save", file)).exit).toBe(0);
  expect(parasIn(file, 3, 1).map(wordsOf)).toEqual(["Bank", "Ditch"]);
  expect(parasIn(file, 4, 1).map(wordsOf)).toEqual(["Bank ¶ Ditch"]);
  expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/ Campion \| \{[a-z0-9]+\} Bank ¶ Ditch \|$/mu);
});
