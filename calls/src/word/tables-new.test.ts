// A table typed in the text of a Word file as its rows, with or without a line of its own over them: how it looks.
import { expect, it } from "vitest";
import { decided } from "../testing/calls.ts";
import { table } from "../testing/word.ts";
import { cell, file, grid, itemOf, lines, p, saved, under } from "../testing/word-folder.ts";

/** More words than a note under a table has. */
const REST = `The rest of the text ${"goes on over the page and ".repeat(12)}ends.`;
const plain = file(p("Words."), p(REST));
/** The lines of the last table: its own, without the counts, and its rows. */
const tableOf = (lines: readonly string[]): string[] => lines.slice(lines.findLastIndex((l) => l.includes("⟦table"))).filter((l) => /⟦table|^(?:\[height[^\]]*\] )?\|/u.test(l)).map((l) => l.replace(/⟦table · [^⟧]*columns?(.*)⟧/u, "⟦table$1⟧"));
const made = async (...typed: readonly string[]): Promise<string[]> => tableOf((await saved(plain, under("Words.", ...typed))).lines);
const rows = (all: readonly string[]): string[] => all.filter((l) => !l.includes("⟦"));

it("with nothing in the file to follow a table is finished: a shaded header row that repeats, figures to the right, a bold total under a rule", async () => {
  const s = await saved(plain, under("Words.", "| Item | Fee | Date |", "| Oak | 1,200.50 | 4 May |", "| Ash | 90 | 12 June |", "| Total | 1,290.50 | |"));
  expect(tableOf(s.lines)).toEqual([
    "[kept on one page · rows not split · widths 113 pt, 181 pt, 158 pt] ⟦table · header row · Table Grid⟧",
    "| [shaded D9D9D9] **Item** | [shaded D9D9D9 · right-aligned] **Fee** | [shaded D9D9D9] **Date** |",
    "| Oak | [right-aligned] 1,200.50 | 4 May |",
    "| Ash | [right-aligned] 90 | 12 June |",
    "| **Total** | [right-aligned] **1,290.50** |  |",
  ]);
  expect(s.xml().match(/<w:top w:val="single" w:sz="8" w:space="0" w:color="7F7F7F"\/>/gu)).toHaveLength(3);
});

it("numbers that name something, as a year or a code, are no figures", async () => {
  const [, first] = rows(await made("| Since | Berth | Code | Fee | Name |", "| 2027 | 007 | 14 | £12.00 | Ann |", "| 2028 | 012 | 9 | (3.50) | Bea |"));
  expect(first).toBe("| 2027 | 007 | 14 | [right-aligned] £12.00 | Ann |");
});

it("a header row is shaded in the light of the headings' colour", async () => {
  const styled = file('<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:rPr><w:color w:val="1F3864"/></w:rPr><w:t>Head</w:t></w:r></w:p>', p("Words."));
  const [, head] = tableOf((await saved(styled, under("Words.", "| Item | Note |", "| Oak | old |"))).lines);
  expect(head).toMatch(/shaded (?!D9D9D9)[0-9A-F]{6}/u);
});

it("a short date keeps its line, and the long words beside it wrap in the room that is left", async () => {
  const words = "The hedge along the lane was cut back to the wall. ".repeat(4).trim();
  const [line] = await made("| Date | Remark |", `| 23 September 2027 | ${words} |`);
  expect(line).toContain("widths 135 pt, 317 pt");
});

it("a new table of five rows or fewer stays whole on its page, with the short note under it, and one of more keeps its last two rows together", async () => {
  for (const [what, count, kept] of [
    ["of five rows or fewer stays whole on its page, with the short note under it", 5, "kept on one page"],
    ["of more keeps its last two rows together", 6, "last rows kept"],
  ] as const) {
    const typed = Array.from({ length: count }, (_x, k) => `| Row ${"abcdefg"[k]} | words |`);
    expect((await made(...typed))[0], what).toContain(kept);
    const s = await saved(file(p("Words.")), under("Words.", ...typed, "A short note."));
    expect(s.xml().split("<w:tbl>")[1]?.split("<w:tr>").at(-1), what).toContain("<w:keepNext/>");
  }
});

const HEAD = { tc: '<w:shd w:val="clear" w:color="auto" w:fill="1F3864"/>', look: '<w:b/><w:color w:val="FFFFFF"/>' };
const RULES = '<w:tblW w:w="6000" w:type="dxa"/><w:tblBorders><w:top w:val="single" w:sz="12" w:color="1F3864"/><w:bottom w:val="single" w:sz="12" w:color="1F3864"/></w:tblBorders>';
const RIGHT = '<w:jc w:val="right"/>';
const own = file(p("Words."), grid(RULES, cell("Item", HEAD) + cell("Fee", { ...HEAD, props: RIGHT }), cell("Oak") + cell("12", { props: RIGHT })), p("End."));

it("a new table is like the one the file has: its lines, its header row's look, its widths", async () => {
  const s = await saved(own, under("End.", "| Tree | Price |", "| Yew | 40 |"));
  expect(rows(tableOf(s.lines))[0]).toBe("| [shaded 1F3864] **Tree** | [shaded 1F3864 · right-aligned] **Price** |");
  expect(tableOf(s.lines)[0]).toContain("widths 150 pt, 150 pt");
  expect(s.xml().split("<w:tbl>").at(-1)).toContain('<w:top w:val="single" w:sz="12" w:color="1F3864"/>');
});

it("the look words on a new table's line are its look: lines, widths in any unit, a gutter, a width in per cent, its cells' font", async () => {
  for (const [typed, shown] of [
    ["no lines", "no lines"],
    ["no borders", "no lines"],
    ["widths 100 pt, 200 pt", "widths 100 pt, 200 pt"],
    ["widths 100, 200 pt", "widths 100 pt, 200 pt"],
    ["widths 50 mm, 5 cm", "widths 142 pt, 142 pt"],
    ["fixed columns · widths 2 in, 1 in", "fixed columns · widths 144 pt, 72 pt"],
    ["gutter 10 pt", "gutter 10 pt"],
    ["kept on one page", "kept on one page"],
    ["width 60%", "width 60%"],
    ["cells 6 pt after", "cells 6 pt after"],
    ["Cambria 10 pt · colour 1F3864 · lang de-DE", "Cambria 10 pt · colour 1F3864 · lang de-DE"],
  ] as const) {
    const [line] = await made(`[${typed}] ⟦table⟧`, ...["Oak", "Ash", "Elm", "Yew", "Box", "Fir", "Bay"].map((x) => `| ${x} | old |`));
    for (const word of shown.split(" · ")) expect(line, typed).toContain(word);
  }
});

it("rows N on a table's line is the height of each, at least or exactly, in any unit", async () => {
  expect(rows(await made("[rows 20 mm] ⟦table⟧", "| Oak | old |"))[0]).toMatch(/^\[height 20 mm\]/u);
  expect(rows(await made("[rows at least 2 cm] ⟦table⟧", "| Oak | old |"))[0]).toMatch(/^\[height at least 20 mm\]/u);
});

it("a shade on the line is the header row's, and a header row is one only where the line lets it be", async () => {
  expect(rows(await made("[header shaded D9E2F3] ⟦table⟧", "| A | B |", "| x | y |"))).toEqual(["| [shaded D9E2F3] **A** | [shaded D9E2F3] **B** |", "| x | y |"]);
  expect(rows(await made("[no header row] ⟦table⟧", "| A | B |", "| x | y |"))[0]).toBe("| A | B |");
  expect(rows(await made("[no lines] ⟦table⟧", "| A | B |", "| x | y |"))[0]).toBe("| A | B |");
  expect(await made("[no lines · header row] ⟦table⟧", "| A | B |", "| x | y |")).toEqual([expect.stringContaining("header row"), "| [shaded D9D9D9] **A** | [shaded D9D9D9] **B** |", "| x | y |"]);
});

it("a line of table words alone over rows is that table's line, and a word it does not know is told and left out alone", async () => {
  expect((await made("[widths 100 pt, 200 pt]", "| A | B |", "| x | y |"))[0]).toContain("widths 100 pt, 200 pt");
  const s = await saved(plain, under("Words.", "[no lines · sparkling] ⟦table⟧", "| A | B |", "| x | y |"));
  expect(tableOf(s.lines)[0]).toContain("no lines");
  expect(s.told).toContain('"sparkling"');
});

it("a table's line with no rows under it, or typed among words, is refused", async () => {
  for (const [what, typed, code] of [
    ["with no rows under it", ["⟦table⟧"], "table_shape"],
    ["typed among words", ["See ⟦table⟧ here."], "read_only_changed"],
  ] as const) {
    const s = await saved(plain, under("Words.", ...typed));
    expect(s.problems.map((x) => x.code), what).toEqual([code]);
    expect(s.file, what).toEqual(plain);
  }
});

it("a rule of dashes under the first row is no row, and its colons align the columns", async () => {
  expect(rows(await made("|Item|Fee|", "|:--|:-:|", "|Oak|12|"))).toEqual(["| [shaded D9D9D9] **Item** | [shaded D9D9D9 · centered] **Fee** |", "| Oak | [centered] 12 |"]);
});

it("cells take the looks typed in them, and join over columns and down them", async () => {
  expect(rows(await made("| [shaded FFF2CC] Oak | [centered] old | tall |", "| [Arial 9 pt] Ash | ⟨merged⟩ | ⟨merged above⟩ |"))).toEqual([
    "| [shaded FFF2CC] **Oak** | [centered] **old** | **tall** |",
    "| [Ash]{Arial 9 pt} | ⟨merged⟩ | ⟨merged above⟩ |",
  ]);
});

it("rows of headings, or of the text's own lines, lay it out: no lines, no header row", async () => {
  expect(await made("| ## Left | ## Right |", "| Words | - Item |")).toEqual([expect.stringMatching(/⟦table · Normal Table⟧$/u), "| ## Left | ## Right |", "| Words | - ⟨•⟩ Item |"]);
  const s = await saved(plain, ([first = "", end = "", last = ""]) => [`| ${first} | Beside |`, end, last]);
  expect(tableOf(s.lines)).toEqual([expect.stringMatching(/⟦table · Normal Table⟧$/u), "| Words. | Beside |"]);
  expect(rows(await made("| Task | Steps |", "| Dig | - Spade ¶ - Fork |"))[0]).toContain("**Task**");
});

it("between two tables, and after one that ends the text, stands the empty paragraph that Word needs", async () => {
  const s = await saved(plain, (all) => under("rest", "| E | F |")(under("Words.", "| A | B |", "", "| C | D |")(all)));
  expect(s.lines.map((l) => (l.startsWith("|") ? "row" : l.includes("⟦table") ? "table" : l))).toEqual(["Words.", "table", "row", "", "table", "row", REST, "table", "row", "[Calibri 1 pt · 0 pt after · line 1]"]);
  expect(s.notes).toEqual(expect.arrayContaining(["table_apart", "table_last"]));
});

it("a table goes first in the text, and rows of an old table under a new line are the new table's", async () => {
  const s = await saved(own, (all) => ["| A | B |", ...all.flatMap((l) => (l.includes("⟦table") ? ["[no lines] ⟦table⟧"] : [l.replace(/^\{\w{6}\} (?=\|)/u, "")]))]);
  expect(s.lines[0]).toContain("⟦table");
  expect(s.lines.filter((l) => l.includes("⟦table"))).toHaveLength(2);
  expect(tableOf(s.lines)[0]).toContain("no lines");
});

it("a line and rows copied from the folder make the same table again", async () => {
  const from = file(p("Words."), table([["Oak", "12"], ["Ash", "7"]]), p("End."));
  const copied = await saved(from, (all) => [...all.slice(0, 5), "Between.", ...all.slice(1, 4).map((l) => l.replace(/^\{\w{6}\} /u, "")), ...all.slice(5)]);
  const tables = copied.lines.join("\n").split(/^(?=.*⟦table)/mu).slice(1).map((t) => t.split("\n").slice(0, 3).join("\n").replace(/kept on one page · |rows not split · /gu, ""));
  expect(tables[1]).toBe(tables[0]);
});

it("the empty paragraph between two tables takes no number from the item over them, and a tracked one can be rejected", async () => {
  const listed = file(p("One", itemOf(2)), p("Two", itemOf(2)), grid("", cell("Oak") + cell("1")), p("End."));
  const typed = (all: string[]) => under("Two", "| Yew | 2 |", "")(all);
  const s = await saved(listed, typed);
  expect(s.lines.filter((l) => !l.includes("⟦"))).toEqual(["- ⟨1.⟩ One", "- ⟨2.⟩ Two", "| Yew | 2 |", "", "| Oak | 1 |", "End."]);
  const rejected = await decided((await saved(listed, typed, { tracked: true })).file, "reject");
  expect(await lines(rejected)).toEqual(await lines(listed));
});
