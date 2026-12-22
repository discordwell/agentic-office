// A size, a space, a width or a spacing no Word file holds, typed on a line: that line is refused with the least or
// the most it takes, and the save's other lines are written; it stopped the whole save on an error once the file was
// written. What Word takes is taken: a spacing from 0.06 to 132 lines, a tab stop left of the margin. A height in
// points where a line takes none is refused too, with what to write, and is no font of that name.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const cell = (text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(text)}</w:tc>`;
const BODY = `${para("Plain words.")}<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell("Peg")}${cell("Oak")}</w:tr></w:tbl>${para("Last line.")}`;

/** Where a look word goes: on a line, a new line, a cell, a span, the table's line, a new table's or the page's. */
const PLACES = {
  line: (l: string, w: string) => l.replace(/^(\{\w+\}) Plain/u, `$1 [${w}] Plain`),
  "new line": (l: string, w: string) => l.replace(/^(\{\w+\} Plain .*)$/u, `$1\n[${w}] A new line.`),
  cell: (l: string, w: string) => l.replace("| Peg |", `| [${w}] Peg |`),
  span: (l: string, w: string) => l.replace("Plain", `[Plain]{${w}}`),
  table: (l: string, w: string) => l.replace(/^(\{\w+\}) (?:\[[^\]]*\] )?⟦table/u, `$1 [${w}] ⟦table`),
  "new table": (l: string, w: string) =>
    l.replace(/^(\{\w+\} Plain .*)$/u, `$1\n[${w}] ⟦table⟧\n| Ash | Elm |\n| Yew | Fir |`),
  page: (l: string, w: string) => l.replace(/^\[[^\]]*\] (⟦end of the document⟧)$/u, `[${w}] $1`),
} as const;

/** Saves the file with the word typed in its place and the last line's words changed. */
async function typed(place: keyof typeof PLACES, word: string, ...flags: string[]) {
  const file = wordFile("Guide.docx", BODY);
  await runAo(["open", file], {});
  editBody(file, (ls) => {
    const now = ls.map((l) => PLACES[place](l, word).replace("Last line.", "Last words."));
    expect(now.filter((l, k) => l !== ls[k])).toHaveLength(2);
    return now;
  });
  const saved = await runAo(["save", file, ...flags], {});
  return { file, exit: saved.exit, text: saved.text };
}

const REFUSED: readonly (readonly [keyof typeof PLACES, string, string])[] = [
  ["line", "line 0", "line 0; it needs 0.06 or more"],
  ["line", "line 140", "line 140; it needs 132 or less"],
  ["line", "2000 pt after", "2000 pt after; it needs 1584 pt or less"],
  ["new line", "2000 pt before", "2000 pt before; it needs 1584 pt or less"],
  ["cell", "indent 2000 pt", "an indent of 2000 pt; it needs 1584 pt or less"],
  ["line", "tabs 2000 pt", "a tab stop at 2000 pt; it needs 1584 pt or less"],
  ["new line", "Arial 2000 pt", "a font size of 2000 pt; it needs 1638 pt or less"],
  ["span", "0.5 pt", "a font size of 0.5 pt; it needs 1 pt or more"],
  ["span", `font ${"Long ".repeat(8)}Name`, "44 letters in a font's name; it needs 31 or less"],
  ["table", "widths 2000 pt, 100 pt", "a column 2000 pt wide; it needs 1584 pt or less"],
  ["new table", "widths 0 pt, 100 pt", "a column 0 pt wide; it needs more than 0 pt"],
  ["table", "width 200%", "width 200%; it needs 100% or less"],
  ["new table", "gutter 200 pt", "gutter 200 pt; it needs 144 pt or less"],
  ["new table", "cells 2000 pt after", "cells 2000 pt after; it needs 1584 pt or less"],
  ["page", "A4 portrait · margins 72 pt · 30 columns", "30 columns; it needs 16 or less"],
  ["page", "2000 × 800 pt · margins 72 pt", "a page side of 2000 pt; it needs 1584 pt or less"],
];

describe("a value no Word file holds", () => {
  it.each(REFUSED)("on a %s, [%s], is refused with what it takes", async (place, word, said) => {
    const { file, exit, text } = await typed(place, word);
    expect(exit, text).toBe(1);
    expect(text).toContain(`${said}.`);
    // The other line is in the file, and the refused one's words are not.
    expect(mainXml(file)).toContain("Last words.");
    expect(mainXml(file)).not.toMatch(/A new line|"40000"|"2800[01]"/u);
  });

  it("is refused with changes tracked too", async () => {
    const { exit, text } = await typed("line", "2000 pt after", "--track");
    expect(exit).toBe(1);
    expect(text).toContain("2000 pt after; it needs 1584 pt or less.");
  });

  it("is refused on a style's line of styles.md", async () => {
    const file = wordFile("Guide.docx", BODY);
    await runAo(["open", file], {});
    const styles = join(`${file}.ao`, "styles.md");
    writeFileSync(styles, readFileSync(styles, "utf8").replace(/^(no marker .*Calibri) 11/mu, "$1 2000"));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain("a font size of 2000 pt; it needs 1638 pt or less.");
  });
});

describe("a value Word takes", () => {
  it.each([
    ["line", "line 0.1", '<w:spacing w:line="24" w:lineRule="auto"/>'],
    ["cell", "line 6", '<w:spacing w:line="1440" w:lineRule="auto"/>'],
    ["line", "tabs -20 pt, 40 pt", '<w:tab w:val="left" w:pos="-400"/>'],
  ] as const)("on a %s, [%s], is written", async (place, word, xml) => {
    const { file, exit, text } = await typed(place, word);
    expect(exit, text).toBe(0);
    expect(mainXml(file)).toContain(xml);
    expect(bodyLines(file).join("\n")).toContain(`[${word}] P`);
    // The folder opens again: what the save noted of itself reads back.
    expect((await runAo(["open", file], {})).exit).toBe(0);
  });
});

describe("a height in points where a line takes none", () => {
  it.each([
    ["line", "line exactly 14 pt", "line spacing as line 1.15"],
    ["new line", "line 14 pt", "line spacing as line 1.15"],
    ["cell", "line at least 14 pt", "line spacing as line 1.15"],
    ["table", "rows 2000 pt", "at most 1584 pt"],
    ["new table", "rows 0 pt", "[rows 143.5 mm]"],
    ["table", "height at least 24 pt", "[rows at least 20 mm] on its ⟦table⟧ line"],
    ["table", "row height 8 mm", "[rows at least 20 mm] on its ⟦table⟧ line"],
    ["new table", "height 24 pt", "[rows at least 20 mm] on its ⟦table⟧ line"],
    ["line", "height at least 24 pt", "before its first |"],
    ["new line", "rows 24 pt", "before its first |"],
    ["cell", "height 24 pt", "before its first |"],
    ["cell", "rows at least 24 pt", "before its first |"],
  ] as const)("on a %s, [%s], is refused and is no font", async (place, word, said) => {
    const { file, exit, text } = await typed(place, word);
    expect(exit, text).toBe(1);
    expect(text).toContain(`[${word}] is not written: write`);
    expect(text).toContain(said);
    expect(mainXml(file)).not.toContain("rFonts");
  });
});
