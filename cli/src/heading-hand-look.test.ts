// A heading style new to the document, given to lines a person set apart by hand, keeps their look: the style takes
// the colour and weight those lines had and the body's font, whether the file defines the style or the save adds
// Word's built-in; its size stays the style's. Where the document already has headings of another level, the new
// level follows those. The receipt says the look the lines had before the save.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { editStyles, mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (text: string, props: string): string =>
  `<w:r>${props === "" ? "" : `<w:rPr>${props}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (text: string, props = "", own = ""): string =>
  `<w:p>${own === "" ? "" : `<w:pPr>${own}</w:pPr>`}${run(text, props)}</w:p>`;
const styled = (text: string, style: string): string =>
  `<w:p><w:pPr><w:pStyle w:val="${style}"/></w:pPr>${run(text, "")}</w:p>`;
const ARIAL = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>';
const BOLD = "<w:b/>";
const size = (half: number): string => `<w:sz w:val="${half}"/><w:szCs w:val="${half}"/>`;

/** The file's w:style of `id` as saved: its run properties. */
function rPrOf(file: string, id: string): string {
  const styles = mainXml(file, "/word/styles.xml");
  const def =
    new RegExp(`<w:style [^>]*w:styleId="${id}"[\\s\\S]*?</w:style>`, "u").exec(styles)?.[0] ?? "";
  return /<w:rPr>([\s\S]*?)<\/w:rPr>/u.exec(def)?.[1] ?? "";
}

/** A style's face as the rule reads it: bold, its colour (null: the body's), its own typeface, its size. */
const faceOf = (rPr: string) => ({
  bold: /<w:b\/>/u.test(rPr),
  colour: /<w:color w:val="(?!auto|000000)([0-9A-F]{6})"/u.exec(rPr)?.[1] ?? null,
  font: /<w:rFonts [^>]*w:ascii="([^"]*)"/u.exec(rPr)?.[1] ?? null,
  half: /<w:sz w:val="(\d+)"/u.exec(rPr)?.[1] ?? null,
});

/** The lines holding these words given the tag, their own look taken off, as a model tidying by hand writes them. */
const retagged = (tags: readonly (readonly [string, string])[]) => (lines: string[]) =>
  lines.map((l) => {
    const hit = tags.find(([, words]) => l.includes(words));
    const anchor = /^\{[0-9a-z]{6}\}/u.exec(l)?.[0];
    return hit === undefined || anchor === undefined ? l : `${anchor} [${hit[0]}] ${hit[1]}`;
  });

/** Heading 1 as a generator writes it, no paragraph of it yet: a light face, 16 pt, blue, not bold. */
const GENERATED_H1 =
  '<w:rFonts w:ascii="Calibri Light" w:hAnsi="Calibri Light"/><w:color w:val="2E74B5"/><w:sz w:val="32"/><w:szCs w:val="32"/>';

it("a heading style the file defines but no line uses takes the bold black look of the lines it heads, in the body's font", async () => {
  const file = wordFile(
    "Club guide.docx",
    [
      para("Quarry Pond Rowing Club", `${ARIAL}${BOLD}${size(40)}`, '<w:jc w:val="center"/>'),
      para("Joining", `${BOLD}${size(32)}`),
      para("New members sign the safety sheet before their first outing."),
      para("Boats", `${ARIAL}${BOLD}${size(28)}`),
      para("Each boat goes out with a cox and a full crew."),
    ].join(""),
  );
  editStyles(file, (xml) =>
    xml.replace(
      /(<w:style [^>]*w:styleId="Heading1"[\s\S]*?<w:rPr>)[\s\S]*?(<\/w:rPr>)/u,
      `$1${GENERATED_H1}$2`,
    ),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(
    file,
    retagged([
      ["Title", "Quarry Pond Rowing Club"],
      ["Heading 1", "Joining"],
      ["Heading 1", "Boats"],
    ]),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  // The lines were bold and black; the body is Calibri; Heading 1 is 16 pt and Title 28 pt, as the file defines them.
  expect(faceOf(rPrOf(file, "Heading1"))).toEqual({
    bold: true,
    colour: null,
    font: "Calibri",
    half: "32",
  });
  expect(faceOf(rPrOf(file, "Title"))).toEqual({
    bold: true,
    colour: null,
    font: null,
    half: "56",
  });
  // The receipt says the look the line had before the save, not the cleared one.
  expect(saved.text).toMatch(
    /Heading 1 is new to this document: [^;]*; \{\w+\} was [^;]*16 pt bold/u,
  );
});

it("a heading style the save adds takes the colour and weight of the line it heads, its size Word's", async () => {
  const file = wordFile(
    "Club guide.docx",
    [
      para("Boats"),
      para("Each boat goes out with a cox and a full crew."),
      para("Moorings", `${BOLD}<w:color w:val="7B3F00"/>${size(28)}`),
      para("Boats moor at the east pontoon."),
    ].join(""),
  );
  editStyles(file, (xml) =>
    xml.replace(/<w:style [^>]*w:styleId="Heading2"[\s\S]*?<\/w:style>/u, ""),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, retagged([["Heading 2", "Moorings"]]));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  // Word's Heading 2 is 13 pt.
  expect(faceOf(rPrOf(file, "Heading2"))).toEqual({
    bold: true,
    colour: "7B3F00",
    font: null,
    half: "26",
  });
});

it("a heading level new to a document whose headings use another level follows those, not the line's look", async () => {
  const file = wordFile(
    "Club guide.docx",
    [
      styled("Boats", "Heading1"),
      para("Each boat goes out with a cox and a full crew."),
      para("Moorings", `${BOLD}${size(28)}`),
      para("Boats moor at the east pontoon."),
    ].join(""),
  );
  const blue = '<w:color w:val="2F5496"/>';
  editStyles(file, (xml) =>
    xml.replace(/(<w:style [^>]*w:styleId="Heading[12]"[\s\S]*?<w:rPr>)/gu, `$1${blue}`),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, retagged([["Heading 2", "Moorings"]]));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(faceOf(rPrOf(file, "Heading2")).colour).toBe("2F5496");
});
