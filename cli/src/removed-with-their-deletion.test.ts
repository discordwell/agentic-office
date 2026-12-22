// A Word paragraph or table row that holds a pending deletion, deleted by a save that writes directly: the struck words
// go with it. A paragraph's came to stand at the start of the next one, so that turning them down there put them in it,
// and the row's deletion was refused. The receipt says whose deletion went and what it struck. A tracked save leaves it
// in the paragraph, which stays to be decided whole.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { p, r } from "./testing/pond.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const JUNO = 'w:author="Juno Fairlie" w:date="2026-11-26T11:00:00Z"';
const struck = (id: number, words: string): string =>
  `<w:del w:id="${id}" ${JUNO}><w:r><w:delText xml:space="preserve">${words}</w:delText></w:r></w:del>`;
const LINE: Readonly<Record<string, string>> = {
  "at its end": p(r("Late books pay a fee"), struck(4, " of ten pence")),
  "at its start": p(struck(4, "Very "), r("late books pay a fee")),
  "in its middle, twice": p(r("Late "), struck(4, "library "), r("books pay"), struck(5, " us"), r(" a fee")),
};
const library = (line: string, ...after: string[]): string =>
  wordFile("Library.docx", [p(r("Library rules.")), line, ...after].join(""));
const REST = [p(r("Bags stay at the door.")), p(r("Ask the desk for help."))];

/** The save of `file` with the line of the fee taken out, and its ↳ lines with it. */
async function without(file: string, ...flags: string[]) {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) => ls.filter((l) => !/ate books pay|^\s*↳/u.test(l)));
  const saved = await runAo(["save", file, ...flags], {});
  expect(saved.exit, saved.text).toBe(0);
  return saved.text;
}
const paragraphs = (file: string): string[] => mainXml(file).match(/<w:p[ >][\s\S]*?<\/w:p>/gu) ?? [];
const wordsIn = (xml: string): string => [...xml.matchAll(/<w:(?:t|delText)[^>]*>([^<]*)</gu)].map((m) => m[1]).join("");

describe("a paragraph with Juno's pending deletion, deleted directly", () => {
  it.each(Object.entries(LINE))("%s takes the struck words with it, and the receipt says so", async (_, line) => {
    const file = library(line, ...REST);
    const said = await without(file);
    expect(paragraphs(file).map(wordsIn)).toEqual([
      "Library rules.",
      "Bags stay at the door.",
      "Ask the desk for help.",
    ]);
    expect(mainXml(file)).not.toContain("w:del ");
    expect(said).toMatch(/was line 2: deleted "[^"]*", and with it Juno Fairlie's pending deletion of "/u);
    expect(bodyLines(file).filter((l) => l.includes("↳"))).toEqual([]);
  });

  it("as the body's last line takes them with it too, and the receipt says so", async () => {
    const file = library(LINE["at its end"] ?? "");
    const said = await without(file);
    expect(paragraphs(file).map(wordsIn)).toEqual(["Library rules."]);
    expect(said).toContain(`deleted "Late books pay a fee", and with it Juno Fairlie's pending deletion of " of ten pence"`);
  });

  it("leaves Juno's deletion in the next paragraph as it is", async () => {
    const file = library(LINE["at its end"] ?? "", p(struck(8, "All "), r("bags stay at the door.")), ...REST.slice(1));
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (ls) => {
      const at = ls.findIndex((l) => l.includes("ate books pay"));
      return ls.filter((_l, k) => k !== at && k !== at + 1);
    });
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(paragraphs(file).map(wordsIn)).toEqual([
      "Library rules.",
      "All bags stay at the door.",
      "Ask the desk for help.",
    ]);
    expect(mainXml(file).match(/<w:del /gu)).toHaveLength(1);
  });
});

it("a table's row deleted directly takes Juno's deletion in its cell with it, and the receipt says so", async () => {
  const cell = (s: string): string => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${s}</w:tc>`;
  const row = (...cells: string[]): string => `<w:tr>${cells.map(cell).join("")}</w:tr>`;
  const grid = '<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>';
  const atlas = row(p(r("Atlas"), struck(4, " and maps")), p(r("Ten pence")));
  const rows = [row(p(r("Item")), p(r("Fee"))), atlas, row(p(r("Novel")), p(r("Free")))];
  const file = library(`<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>${grid}${rows.join("")}</w:tbl>`, ...REST);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) => ls.filter((l) => !/Atlas|and maps/u.test(l)));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(paragraphs(file).map(wordsIn).slice(1, 5)).toEqual(["Item", "Fee", "Novel", "Free"]);
  expect(mainXml(file)).not.toContain("w:del ");
  expect(saved.text).toContain(`deleted "Atlas | Ten pence", and with it Juno Fairlie's pending deletion of " and maps"`);
});

it("deleted in a tracked save, keeps Juno's deletion in the paragraph that waits to be decided", async () => {
  const file = library(LINE["at its end"] ?? "", ...REST);
  const said = await without(file, "--track");
  expect(wordsIn(paragraphs(file)[1] ?? "")).toBe("Late books pay a fee of ten pence");
  expect(said).not.toContain("and with it");
});
