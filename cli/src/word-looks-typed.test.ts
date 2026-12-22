// A look typed in the [ ] of a new Word line in the words people use for it, `[center]`, `[space after 12pt]`, `[red]`,
// is that look: most were refused as styles the document has not, and `[space after 12 pt]` set a typeface called "space
// after". A style of the document that goes by such a word is still that style, and a word in capitals the text's own.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

/** The last paragraph's XML after a save with `line` typed under a page of one line. */
async function typed(line: string) {
  const file = wordFile("Net loft.docx", para("Nets are mended in March."));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) => ls.flatMap((l) => (l.includes("Nets are mended") ? [l, line] : [l])));
  const out = await runAo(["save", file], {});
  const paras = [...mainXml(file).matchAll(/<w:p(?: [^>]*)?(?:\/>|>.*?<\/w:p>)/gsu)].map(([p]) => p);
  const xml = paras.at(-1) ?? "";
  return { ...out, xml, words: xml.replaceAll(/<[^>]+>/gu, "") };
}

describe("a look in the words people use for it", () => {
  it.each([
    ["center", /<w:jc w:val="center"\/>/u],
    ["align: right", /<w:jc w:val="(?:right|end)"\/>/u],
    ["justify", /<w:jc w:val="both"\/>/u],
    ["red", /<w:color w:val="FF0000"\/>/u],
    ["text color C00000", /<w:color w:val="C00000"\/>/u],
    ["highlighted", /<w:highlight w:val="yellow"\/>/u],
    ["space after 12 pt", /<w:spacing [^>]*w:after="240"/u],
    ["12pt before", /<w:spacing [^>]*w:before="240"/u],
    ["line spacing 1.5", /<w:spacing [^>]*w:line="360"/u],
    ["double spaced", /<w:spacing [^>]*w:line="480"/u],
    ["indent 0.5 in", /<w:ind [^>]*w:(?:left|start)="720"/u],
    ["hanging indent 1 cm", /<w:ind [^>]*w:hanging="567"/u],
    ["font: Georgia, 14 pt", /<w:rFonts [^>]*w:ascii="Georgia"[^]*<w:sz w:val="28"\/>/u],
    ["new page", /<w:pageBreakBefore\/>/u],
    ["border bottom", /<w:pBdr><w:bottom /u],
    ["no space after", /<w:spacing [^>]*w:after="0"/u],
    ["right tab 6 in", /<w:tab w:val="(?:right|end)" w:pos="8640"\/>/u],
    ["Georgia", /<w:rFonts [^>]*w:ascii="Georgia"/u],
    ["bulleted list", /<w:pStyle w:val="ListBullet"\/>/u],
  ])("[%s] is it", async (look, holds) => {
    const { exit, text, xml, words } = await typed(`[${look}] Floats go on last.`);
    expect(exit, text).toBe(0);
    expect(xml).toMatch(holds);
    expect(words).toBe("Floats go on last.");
    expect(text).toContain(`\`[${look}]\` read as \``);
  });

  it("holds beside other looks, parted by commas or spaces, and in a [ ] of its own", async () => {
    for (const looks of ["[size 14, bold, center]", "[bold 14pt centered]", "[bold] [center] [size 14]"]) {
      const { exit, text, xml, words } = await typed(`${looks} Floats go on last.`);
      expect(exit, `${looks}: ${text}`).toBe(0);
      expect(xml).toMatch(/<w:jc w:val="center"\/>/u);
      expect(xml).toMatch(/<w:b\/>[^]*<w:sz w:val="28"\/>/u);
      expect(words).toBe("Floats go on last.");
    }
  });

  it("sets the room before and after where both are typed with a comma between, and no typeface", async () => {
    const { exit, text, xml } = await typed("[space before 6 pt, space after 9 pt] Floats go on last.");
    expect(exit, text).toBe(0);
    expect(xml).toMatch(/<w:spacing (?=[^>]*w:before="120")(?=[^>]*w:after="180")/u);
    expect(xml).not.toContain("<w:rFonts");
  });

  it.each([
    ["spacing 6 pt", "[6 pt after] Floats go on last."],
    ["margin 6 pt", "[6 pt after] Floats go on last."],
    ["strikethrough", "~~Floats go on last.~~"],
    ["all caps", "FLOATS GO ON LAST."],
    ["small caps", "Floats go on last."],
    ["letter spacing 1 pt", "Floats go on last."],
    ["bold shadow 3 pt", "Floats go on last."],
  ])("[%s], which no [ ] sets, is refused with a line that has no such bracket in the text", async (look, line) => {
    const { exit, text } = await typed(`[${look}] Floats go on last.`);
    expect(exit).toBe(1);
    expect(text).toContain(`write instead: ${line}`);
  });

  it.each(["letter spacing 1 pt", "bold line height 14 pt", "shaded 10 pt", "underline 1 pt", "exactly 14 pt", "raised 3 pt"])(
    "[%s] sets no typeface and no size",
    async (look) => {
      const { exit, xml } = await typed(`[${look}] Floats go on last.`);
      expect(exit).toBe(1);
      expect(xml).not.toMatch(/<w:rFonts|<w:sz /u);
    },
  );

  it("a size after a shading is the words'", async () => {
    const { exit, text, xml } = await typed("[shaded DDEBF7 10 pt] Floats go on last.");
    expect(exit, text).toBe(0);
    expect(xml).toMatch(/<w:shd [^>]*w:fill="DDEBF7"/u);
    expect(xml).toMatch(/<w:sz w:val="20"\/>/u);
    expect(xml).not.toContain("<w:rFonts");
  });

  it("holds in a table's cell", async () => {
    const { exit, text } = await typed("| Net | Floats |\n| Herring | [align right] 40 |");
    expect(exit, text).toBe(0);
    expect(text).toContain("`[align right]` read as `[right-aligned]`");
  });
});

it("[Caption] is Word's own style in a file that does not define it", async () => {
  const { exit, text, xml } = await typed("[Caption] Figure 1. Floats on the head rope");
  expect(exit, text).toBe(0);
  expect(xml).toContain('<w:pStyle w:val="Caption"/>');
});

it("a word in a [ ] with a capital is no look", async () => {
  const { exit, text } = await typed("[Red] Two nets are torn.");
  expect(exit).toBe(1);
  expect(text).toContain('no paragraph style "Red"');
});
