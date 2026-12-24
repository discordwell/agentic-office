// ao check on a Word file typed plain that was given styles: the typefaces that come with them are the wish, a new title
// of the contents among them, and so is one typeface for the whole text; and a style changed while words were is named.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { withStyles, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function findings(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const TEXT = [
  ["GENERAL", "Part"],
  ["Everybody who works in the shed reads this booklet once a year.", "Terms"],
  ["BEFORE YOU START", "Part"],
  ["Open both doors and look at the floor.", "Terms"],
  ["AT THE END OF THE DAY", "Part"],
  ["Hang the tools back on the board.", "Note"],
] as const;

const style = (id: string, face: string, size: number): string =>
  `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${id}"/><w:rPr><w:rFonts w:ascii="${face}" w:hAnsi="${face}"/><w:sz w:val="${size * 2}"/></w:rPr></w:style>`;

/** The booklet with each line in the style `of` gives it; the style its lines were typed in shows in `face`. */
function booklet(of: (own: string) => string, face: string, first = ""): string {
  const file = wordFile("Booklet.docx", first + TEXT.map(([text, own]) => para(text, of(own))).join(""));
  withStyles(file, [style("Typed", face, 11), style("Part", "Calibri", 14), style("Terms", "Cambria", 11), style("Title2", "Cambria", 16)].join(""));
  return file;
}

it("says nothing of the typefaces of the styles that a plain text was given, nor of a new title's", async () => {
  const plain = booklet(() => "Typed", "Consolas");
  const now = booklet((own) => (own === "Note" ? "Typed" : own), "Cambria", para("Contents", "Title2"));
  expect(await findings(now, plain)).toEqual([]);
});

it("names one style that changed under the whole text while a line was added, and not where the typeface is all that is new", async () => {
  const plain = booklet(() => "Typed", "Consolas");
  expect(await findings(booklet(() => "Typed", "Cambria"), plain)).toEqual([]);
  expect(await findings(booklet(() => "Typed", "Cambria", para("Sweep the floor last.", "Typed")), plain)).toEqual([
    expect.stringContaining('- the style "Typed" (Consolas 11 before, Cambria 11 now): 6 paragraphs nobody wrote anew look otherwise than before.'),
  ]);
});
