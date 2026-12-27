// ao check on new lines of a Word file put between two things that belong together: a caption and its table, and a line
// that leads into a list.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para, run } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const TABLE = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid>${[["Post", "Depth"], ["North", "1.2 m"], ["Mid", "2.4 m"]].map((r) => `<w:tr>${r.map((c) => `<w:tc><w:p>${run(c)}</w:p></w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`;
const item = (text: string): string => `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>${run(text)}</w:p>`;
const CAPTION = para("Table 1. Depth at the posts");
const LEAD = para("Two things are to be done before the winter:");
const LIST = `${item("Clear the grid of branches")}${item("Mend the rail by the north post")}`;
const FIRST = para("The weir was looked over on two days in June.");
const LAST = para("The work is paid for out of the fund for the river.");
const report = (...parts: string[]): string => wordFile("Weir.docx", [FIRST, ...parts, LAST].join(""));
const NOON = para("The posts were read at noon.");

async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => /parts? the two now/u.test(l));
}

it("names a new line between a caption and its table, above it or under it", async () => {
  expect(await said(report(CAPTION, NOON, TABLE), report(CAPTION, TABLE))).toEqual([
    '- the caption "Table 1. Depth at the posts": it stood right above its table, and a new line parts the two now: "The posts were read at noon.". Put it above the caption, or under the table.',
  ]);
  expect(await said(report(TABLE, NOON, para("They are read each June."), CAPTION), report(TABLE, "<w:p/>", CAPTION))).toEqual([
    '- the caption "Table 1. Depth at the posts": it stood right under its table, and 2 new lines part the two now: "The posts were read at noon.". Put them above the table, or under the caption.',
  ]);
});

it("names a new line between a line that ends in a colon and the list it leads into", async () => {
  expect(await said(report(LEAD, NOON, LIST), report(LEAD, LIST))).toEqual([
    '- the line "Two things are to be done before the winter:": it led into the list right under it, and a new line parts the two now: "The posts were read at noon.". Put it above that line, or after the list.',
  ]);
});

it("says nothing of new lines beside the two, of a new item, or of one that leads in itself", async () => {
  expect(await said(report(NOON, CAPTION, TABLE, para("They are read each June."), LEAD, item("Paint the marks anew"), LIST), report(CAPTION, TABLE, LEAD, LIST))).toEqual([]);
  expect(await said(report(LEAD, para("Of these the first is the more urgent:"), LIST), report(LEAD, LIST))).toEqual([]);
  expect(await said(report(CAPTION, NOON, TABLE), report(CAPTION, NOON, TABLE))).toEqual([]);
});

it("says nothing of a short line under a caption that tells what the figures of its table are", async () => {
  for (const note of ["All depths in metres at low water.", "Mean of three readings at each post.", "In £ a metre.", "Source: own readings, June 2031."]) expect(await said(report(CAPTION, para(note), TABLE), report(CAPTION, TABLE))).toEqual([]);
  for (const line of ["All posts were painted in June.", "In June the posts were painted."]) expect(await said(report(CAPTION, para(line), TABLE), report(CAPTION, TABLE))).toHaveLength(1);
});
