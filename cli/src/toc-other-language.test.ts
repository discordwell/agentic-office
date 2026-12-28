// A table of contents whose \t names styles as another language's Word shows them ("Überschrift 1;1"), while the file
// has their names in English: the save finds the style by the entries the table has, and loses none of them.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { drawing, PAGE_BREAK, para, toc, withTocStyles, writtenEntries } from "./testing/toc.ts";
import { editStyles, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** A guide whose table is made by `instr` and lists these paragraphs, [style, level, words]. */
function guide(instr: string, paras: readonly (readonly [string, number, string])[]): string {
  const file = withTocStyles(
    wordFile(
      "Guide.docx",
      [
        para("Contents"),
        toc(paras.map(([, level, words]) => [level, words, "2"] as const), instr),
        PAGE_BREAK,
        ...paras.map(([style, , words]) => para(words, style)),
        para("The last words."),
      ].join(""),
    ),
  );
  editStyles(file, (xml) =>
    xml.replace(
      "</w:styles>",
      '<w:style w:type="paragraph" w:styleId="IntenseQuote"><w:name w:val="Intense Quote"/><w:basedOn w:val="Normal"/></w:style></w:styles>',
    ),
  );
  return file;
}
const pages = (...lines: readonly string[]) => drawing([["Contents"], [...lines, "The last words."]]);

it("keeps the headings that \\t names in German, and takes a new one in", async () => {
  const file = guide(' TOC \\h \\z \\t "Überschrift 1;1;Überschrift 2;2" ', [
    ["Heading1", 1, "Berths"],
    ["Heading2", 2, "Dues"],
    ["Heading1", 1, "Boats"],
  ]);
  await runAo(["open", file], {});
  editBody(file, (lines) => lines.flatMap((l) => (l.includes("# Boats") ? [l, "", "## Skiffs"] : [l.replace("## Dues", "## Dues for a year")])));
  const saved = await runAo(["save", file], pages("Berths", "Dues for a year", "Boats", "Skiffs"));
  expect(saved.text).toContain("The table of contents was updated to the headings");
  expect(writtenEntries(file)).toEqual(["1 Berths⇥2", "2 Dues for a year⇥2", "1 Boats⇥2", "2 Skiffs⇥2"]);
});

it("keeps the paragraphs of another style that \\t names so beside the headings", async () => {
  const file = guide(' TOC \\o "1-1" \\h \\z \\t "Intensives Zitat;3" ', [
    ["Heading1", 1, "Berths"],
    ["IntenseQuote", 3, "A berth is let for a year."],
    ["Heading1", 1, "Boats"],
  ]);
  await runAo(["open", file], {});
  editBody(file, (lines) => lines.map((l) => l.replace("let for a year", "let for two years").replace("# Boats", "# Boats and masts")));
  const saved = await runAo(["save", file], pages("Berths", "A berth is let for two years.", "Boats and masts"));
  expect(saved.text).toContain("The table of contents was updated to the headings");
  expect(writtenEntries(file)).toEqual(["1 Berths⇥2", "3 A berth is let for two years.⇥2", "1 Boats and masts⇥2"]);
});
