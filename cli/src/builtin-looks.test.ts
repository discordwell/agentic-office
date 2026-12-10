// A built-in style the document lacks, added as a line takes it, reads as part of the document: a heading level follows
// the file's other heading levels and a Subtitle its Title; where the file has none of the family, it takes the
// body's font and text colour, with no font, colour or letter spacing of its own, as Word's defaults carry.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { editStyles, mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const TAGGED: readonly (readonly [string, string, string])[] = [
  ["Title", "Title", "Riverside allotments"],
  ["Subtitle", "Subtitle", "Members' guide, spring edition"],
  ["Heading 1", "Heading1", "Plots"],
  ["Heading 4", "Heading4", "Water butts"],
  ["Quote", "Quote", "Dig once, plant twice."],
  ["Intense Quote", "IntenseQuote", "Gates shut at dusk."],
];

it("a built-in style the document lacks takes the body's font and colour, with no letter spacing", async () => {
  const file = wordFile("Guide.docx", TAGGED.map(([, , text]) => para(text)).join(""));
  // As a file another program wrote: none of these styles defined.
  editStyles(file, (xml) =>
    xml.replace(
      /<w:style [^>]*w:styleId="(Title|Subtitle|Heading\d|Quote)"[\s\S]*?<\/w:style>/gu,
      "",
    ),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (lines) =>
    lines.map((l) => {
      const hit = TAGGED.find(([, , text]) => l.endsWith(` ${text}`));
      return hit === undefined ? l : l.replace(` ${hit[2]}`, ` [${hit[0]}] ${hit[2]}`);
    }),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  const styles = mainXml(file, "/word/styles.xml");
  const own = TAGGED.map(([, id]) => {
    const def = new RegExp(`<w:style [^>]*w:styleId="${id}"[\\s\\S]*?</w:style>`, "u").exec(
      styles,
    )?.[0];
    const rPr = /<w:rPr>([\s\S]*?)<\/w:rPr>/u.exec(def ?? "")?.[1] ?? "";
    return {
      id,
      defined: def !== undefined,
      font: /<w:rFonts /u.test(rPr),
      colour: /<w:color /u.test(rPr),
      spacing: /<w:spacing /u.test(rPr),
      basedOnNormal: /<w:basedOn w:val="Normal"\/>/u.test(def ?? ""),
    };
  });
  expect(own).toEqual(
    TAGGED.map(([, id]) => ({
      id,
      defined: true,
      font: false,
      colour: false,
      spacing: false,
      basedOnNormal: true,
    })),
  );
});

/** The file's own w:style of `id` as saved, and its run and paragraph properties. */
function defOf(file: string, id: string): { rPr: string; pPr: string } {
  const styles = mainXml(file, "/word/styles.xml");
  const def =
    new RegExp(`<w:style [^>]*w:styleId="${id}"[\\s\\S]*?</w:style>`, "u").exec(styles)?.[0] ?? "";
  return {
    rPr: /<w:rPr>([\s\S]*?)<\/w:rPr>/u.exec(def)?.[1] ?? "",
    pPr: /<w:pPr>([\s\S]*?)<\/w:pPr>/u.exec(def)?.[1] ?? "",
  };
}

/** The file's lines with `text`'s line given the style `tag`. */
const tagged = (tag: string, text: string) => (lines: string[]) =>
  lines.map((l) => (l.endsWith(` ${text}`) ? l.replace(` ${text}`, ` [${tag}] ${text}`) : l));

it("a heading level the file lacks takes the font, colour and weight of its other heading level, its size stepped as Word steps it", async () => {
  const file = wordFile(
    "Review.docx",
    ["Overview", "Text one.", "Details", "Text two."].map(para).join(""),
  );
  // Heading 1 in Word's own look: the theme's heading font, 16 pt, blue, not bold; no heading 2 or 3.
  const major =
    '<w:rFonts w:asciiTheme="majorHAnsi" w:eastAsiaTheme="majorEastAsia" w:hAnsiTheme="majorHAnsi" w:cstheme="majorBidi"/>';
  editStyles(file, (xml) =>
    xml
      .replace(/<w:style [^>]*w:styleId="Heading[23]"[\s\S]*?<\/w:style>/gu, "")
      .replace(
        /(<w:style [^>]*w:styleId="Heading1"[\s\S]*?<w:rPr>)[\s\S]*?(<\/w:rPr>)/u,
        `$1${major}<w:color w:val="2F5496"/><w:sz w:val="32"/><w:szCs w:val="32"/>$2`,
      ),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, tagged("Heading 2", "Details"));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  const { rPr } = defOf(file, "Heading2");
  expect({
    font: /<w:rFonts [^>]*w:asciiTheme="majorHAnsi"/u.test(rPr),
    colour: /<w:color w:val="([0-9A-F]{6})"/u.exec(rPr)?.[1] ?? null,
    bold: /<w:b\/>/u.test(rPr),
    // Word sets heading 1 at 16 pt and heading 2 at 13 pt: this file's 16 pt steps to 13 pt.
    half: /<w:sz w:val="(\d+)"/u.exec(rPr)?.[1] ?? null,
  }).toEqual({ font: true, colour: "2F5496", bold: false, half: "26" });
});

it("a Subtitle the file lacks takes the font, colour and alignment of its Title", async () => {
  const file = wordFile(
    "Review.docx",
    ["Annual review", "Second edition", "Text one."].map(para).join(""),
  );
  editStyles(file, (xml) =>
    xml
      .replace(/<w:style [^>]*w:styleId="Subtitle"[\s\S]*?<\/w:style>/u, "")
      .replace(
        /(<w:style [^>]*w:styleId="Title"[\s\S]*?<w:contextualSpacing\/>)([\s\S]*?<w:rPr>)/u,
        '$1<w:jc w:val="center"/>$2<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:color w:val="7B1E1E"/>',
      ),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (lines) =>
    tagged("Subtitle", "Second edition")(tagged("Title", "Annual review")(lines)),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  const { rPr, pPr } = defOf(file, "Subtitle");
  expect({
    font: /<w:rFonts [^>]*w:ascii="([^"]*)"/u.exec(rPr)?.[1] ?? null,
    colour: /<w:color w:val="([0-9A-F]{6})"/u.exec(rPr)?.[1] ?? null,
    align: /<w:jc w:val="([a-z]+)"/u.exec(pPr)?.[1] ?? null,
  }).toEqual({ font: "Georgia", colour: "7B1E1E", align: "center" });
});
