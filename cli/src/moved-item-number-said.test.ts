// A numbered item that moved, and a line made an item, are said with the number they print now, as a new item is: the
// receipt of such a save is read to see that the list still counts right.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, pPr = ""): string =>
  `<w:p>${pPr === "" ? "" : `<w:pPr>${pPr}</w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
/** The starter's list 2 is numbered, its list 1 bulleted. */
const item = (text: string, list: number): string =>
  para(text, `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${list}"/></w:numPr>`);
const RULES = [
  "Boats are booked by the hour.",
  "Oars go back in the rack.",
  "Lights are carried after dusk.",
  "Dogs stay on the bank.",
];
const rules = (list: number): string =>
  wordFile(
    "Boat rules.docx",
    [
      para("The boathouse opens at six."),
      ...RULES.map((t) => item(t, list)),
      para("Life jackets are worn."),
      para("The boathouse closes at nine."),
    ].join(""),
  );

/** The receipt once `edit` of the body's lines is saved. */
async function receipt(file: string, edit: (ls: string[]) => string[], ...flags: string[]) {
  expect((await runAo(["open", file, ...flags], {})).exit).toBe(0);
  editBody(file, edit);
  const { exit, text } = await runAo(["save", file], {});
  expect(exit, text).toBe(0);
  return text;
}
/** The line of `words` moved to stand after the line of `after`. */
const moved =
  (words: string, after: string) =>
  (ls: string[]): string[] => {
    const line = ls.find((l) => l.includes(words)) ?? "";
    return ls.flatMap((l) => (l === line ? [] : l.includes(after) ? [l, line] : [l]));
  };

describe("an item in its new place", () => {
  it.each([[], ["--track"]])("is said by the number it prints there, moved %s", async (...flags) => {
    const text = await receipt(rules(2), moved("Boats are booked", "Lights are carried"), ...flags);
    expect(text).toContain('moved "Boats are booked by the hour." here from line 2, as item 3.');
  });

  it("is moved without a number where its list has bullets", async () => {
    const text = await receipt(rules(1), moved("Boats are booked", "Lights are carried"));
    expect(text).toMatch(/moved "Boats are booked by the hour\." here from line 2$/mu);
  });

  it("is said by its number where a line of the text joins the list", async () => {
    const text = await receipt(rules(2), (ls) =>
      ls.map((l) => l.replace("Life jackets are worn.", "- Life jackets are worn.")),
    );
    expect(text).toMatch(/^- body\.md line 6: joined the list of \{\w{6}\}, as item 5\.$/mu);
  });
});
