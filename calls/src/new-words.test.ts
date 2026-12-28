// New words are in the language of the words beside them, and a second paragraph in a cell looks like the one over it.
import { expect, test } from "vitest";
import { changed, named } from "./testing/calls.ts";
import { partOf, word } from "./testing/word.ts";

const ENGLISH = '<w:lang w:val="en-GB"/>';
const said = (text: string, look: string, props = ""): string =>
  `<w:p><w:pPr>${props}<w:rPr>${look}</w:rPr></w:pPr><w:r><w:rPr>${look}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const grid = (rows: readonly (readonly string[])[], look: string, props: string): string => {
  const cell = (text: string): string => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${said(text, look, props)}</w:tc>`;
  return `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows.map((r) => `<w:tr>${r.map(cell).join("")}</w:tr>`).join("")}</w:tbl>`;
};
const SMALL = `<w:sz w:val="18"/>${ENGLISH}`;
const CENTRED = '<w:spacing w:before="40" w:after="40"/><w:jc w:val="center"/>';
/** A file in British English on a template in American, with a large table over a small one. */
const file = word(
  said("The berths are let by the year.", ENGLISH) +
    said("The dues are paid in spring.", ENGLISH) +
    grid([["Ten", "Gig"], ["Six", "Skiff"], ["Two", "Barge"]], `<w:color w:val="A02020"/><w:sz w:val="28"/>${ENGLISH}`, '<w:jc w:val="right"/>') +
    said("The boats by berth:", ENGLISH) +
    grid([["Berth", "Boat"], ["North", "Heron"]], SMALL, CENTRED),
);
/** The markup of the paragraph that shows these words. */
const paragraph = (bytes: Uint8Array, words: string): string =>
  [...partOf(bytes).matchAll(/<w:p>.*?<\/w:p>/gu)].map(([p]) => p).find((p) => p.includes(`>${words}<`)) ?? "";

test("a new column's cells and a second paragraph in a cell take the look and the language of the cells beside them", async () => {
  const [head, north] = [await named(file, "Berth |"), await named(file, "North")];
  const column = await changed(file, [
    { line: head, text: "| [centered] Berth | [centered] Boat | [centered] Dues |" },
    { line: north, text: "| [centered] North | [centered] Heron | [centered] 140 |" },
  ]);
  for (const words of ["Dues", "140"]) expect(paragraph(column.file, words)).toBe(said(words, SMALL, CENTRED));
  const row = await changed(file, [{ after: north, text: "| [centered] South | [centered] Tern ¶ Teal |" }]);
  for (const words of ["South", "Tern", "Teal"]) expect(paragraph(row.file, words)).toBe(said(words, SMALL, CENTRED));
  const own = await changed(file, [{ line: north, text: "| [centered] North | [centered] Heron ¶ Teal |" }]);
  expect(paragraph(own.file, "Teal")).toBe(said("Teal", SMALL, CENTRED));
});

test("a new paragraph and the cells of a new table are in the language of the words around them", async () => {
  const text = "The slip is free.\n| Slip | Side |\n| --- | --- |\n| East | Port |";
  const out = await changed(file, [{ after: await named(file, "The dues"), text }]);
  for (const words of ["The slip is free.", "Slip", "Port"]) expect(paragraph(out.file, words)).toContain(`${ENGLISH}</w:rPr><w:t`);
});
