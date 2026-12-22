// A table of a Word file whose own ⟦table⟧ line the agent left out, as in a text typed again, stays with its look and
// its rows as they were typed, wherever they stand now; its line and its rows all left out delete it.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, style = ""): string =>
  `<w:p>${style === "" ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cell = (text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(text)}</w:tc>`;
const row = (...cells: readonly string[]): string => `<w:tr>${cells.map(cell).join("")}</w:tr>`;
const edge = (side: string): string => `<w:${side} w:val="double" w:sz="6" w:space="0" w:color="1F4E79"/>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/><w:tblBorders>${["top", "left", "bottom", "right", "insideH", "insideV"].map(edge).join("")}</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${row("Part", "Weeks")}${row("Drum", "3")}${row("Pawl", "5")}</w:tbl>`;

/** A short page on a slip: a winch with a table of its parts, then the boats. */
async function slip(): Promise<{ readonly file: string; readonly at: string; readonly lines: string[] }> {
  const file = wordFile(
    "Slipway.docx",
    [
      para("Winch", "Heading1"),
      para("The winch takes two people and a third to watch the wire."),
      TABLE,
      para("Each part is greased before it is fitted."),
      para("Boats", "Heading1"),
      para("Three boats are out of the water until the paint is dry."),
    ].join(""),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const at = join(`${file}.ao`, "body.md");
  return { file, at, lines: readFileSync(at, "utf8").trimEnd().split("\n") };
}
const isTable = (l: string): boolean => l.includes("⟦table");
const isRow = (l: string): boolean => /^(?:\{\w+\} ?)?\|/u.test(l);
const bare = (l: string): string => l.replace(/^\{\w+\} ?(?:\[[^\]]*\] ?)*/u, "").replace(/\| \[[^\]]*\] /gu, "| ");

/** What a save makes of the page with its lines through `edit`. */
async function saved(edit: (lines: string[]) => string[]) {
  const { file, at, lines } = await slip();
  writeFileSync(at, `${edit(lines).join("\n")}\n`);
  const out = await runAo(["save", file], {});
  const xml = mainXml(file);
  return { ...out, xml, text: out.text, laid: readFileSync(at, "utf8") };
}
/** The words of each paragraph of the main part in order, and the tables of it. */
const words = (xml: string): string[] =>
  [...xml.matchAll(/<w:p[ >].*?<\/w:p>/gsu)].map((p) =>
    [...p[0].matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((t) => t[1]).join(""),
  );
const tables = (xml: string): string[] => xml.match(/<w:tbl>.*?<\/w:tbl>/gsu) ?? [];

const WHOLE = [
  "Winch",
  "The winch takes two people and a third to watch the wire.",
  "Part",
  "Weeks",
  "Drum",
  "3",
  "Pawl",
  "5",
  "Each part is greased before it is fitted.",
  "Boats",
  "Three boats are out of the water until the paint is dry.",
];

describe("a table's own line left out of a Word file's text", () => {
  it("leaves the table as it is where its rows stay", async () => {
    const { exit, text, xml } = await saved((ls) => ls.filter((l) => !isTable(l)));
    expect(exit, text).toBe(0);
    expect(words(xml)).toEqual(WHOLE);
    expect(tables(xml)).toHaveLength(1);
    expect(tables(xml)[0]).toContain('<w:top w:val="double"');
  });

  it("leaves its look to rows changed, added and taken out", async () => {
    const { exit, text, xml } = await saved((ls) =>
      ls
        .filter((l) => !isTable(l) && !l.includes("Drum"))
        .flatMap((l) => (l.includes("Pawl") ? [l.replace("| 5 |", "| 6 |"), "| Wire | 8 |"] : [l])),
    );
    expect(exit, text).toBe(0);
    const [table = "", ...more] = tables(xml);
    expect(more).toEqual([]);
    expect(words(table)).toEqual(["Part", "Weeks", "Pawl", "6", "Wire", "8"]);
    expect(table).toContain('<w:top w:val="double"');
  });

  it("says that the table stays, and shows its line again", async () => {
    const { text, laid } = await saved((ls) =>
      ls.filter((l) => !isTable(l)).map((l) => l.replace("| 5 |", "| 6 |")),
    );
    expect(text).toContain("to delete a table, leave out its rows with it");
    expect(laid).toMatch(/⟦table · 3 rows × 2 columns/u);
  });

  it("keeps the table where the text is typed again without its anchors", async () => {
    const { exit, text, xml } = await saved((ls) =>
      ls.filter((l) => !isTable(l) && !l.includes("⟦end")).map(bare),
    );
    expect(exit, text).toBe(0);
    expect(words(xml)).toEqual(WHOLE);
    expect(tables(xml)).toHaveLength(1);
    expect(tables(xml)[0]).toContain('<w:top w:val="double"');
    expect(text).not.toContain("takes out most of the body");
  });

  it.each([
    ["with its anchors", (l: string): string => l],
    ["without its anchors", bare],
  ])("moves the table with its part of the text, typed %s", async (_, typed) => {
    const { exit, text, xml } = await saved((ls) => {
      const kept = ls.filter((l) => !isTable(l) && !l.includes("⟦end"));
      const boats = kept.findIndex((l) => l.includes("# Boats"));
      return [...kept.slice(boats), ...kept.slice(0, boats)].map(typed);
    });
    expect(exit, text).toBe(0);
    expect(words(xml)).toEqual([...WHOLE.slice(9), ...WHOLE.slice(0, 9)]);
    expect(tables(xml)).toHaveLength(1);
    expect(tables(xml)[0]).toContain('<w:top w:val="double"');
  });

  it("deletes the table where its rows are left out too", async () => {
    const { exit, text, xml } = await saved((ls) => ls.filter((l) => !isTable(l) && !isRow(l)));
    expect(exit, text).toBe(0);
    expect(tables(xml)).toEqual([]);
    expect(words(xml)).toEqual([...WHOLE.slice(0, 2), ...WHOLE.slice(8)]);
  });
});
