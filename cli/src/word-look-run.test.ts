// Look words typed in a [ ] of a Word file's text, or on a style's line of styles.md, with commas or spaces alone between
// them are read as if ` · ` parted them; bold, italic and underlined there are the words' own marks, and no font. A style's
// name, and a font's, keep the words they hold.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, style = ""): string =>
  `<w:p>${style === "" ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cell = (text: string): string => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(text)}</w:tc>`;
const row = (...cells: readonly string[]): string => `<w:tr>${cells.map(cell).join("")}</w:tr>`;

/** A short page on groynes, with its heading and a table of two boats, laid out. */
async function groynes(): Promise<string> {
  const file = wordFile(
    "Groynes.docx",
    [
      para("Groynes", "Heading1"),
      para("The boats came in at noon."),
      `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${row("Coble", "Weeks")}${row("Dory", "3")}</w:tbl>`,
      para("The towpath is shut in March."),
    ].join(""),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  return file;
}
/** What a save makes of that page with `is` in the place of `was` in one file of its folder. */
async function edited(path: string, was: string | RegExp, is: string) {
  const file = await groynes();
  const at = join(`${file}.ao`, path);
  const text = readFileSync(at, "utf8");
  const typed = text.replace(was, is);
  expect(typed).not.toBe(text);
  writeFileSync(at, typed);
  const out = await runAo(["save", file], {});
  return { ...out, file, xml: mainXml(file), laid: readFileSync(at, "utf8") };
}
/** The paragraph of the main part that holds these words. */
const paraOf = (xml: string, words: string): string =>
  (xml.match(/<w:p>.*?<\/w:p>|<w:p .*?<\/w:p>/gsu) ?? []).find((p) => p.includes(words)) ?? "";

describe("a paragraph's [ ] with no dots between its words", () => {
  it.each([
    ["[centered bold size 14]", ['<w:jc w:val="center"/>', "<w:b/>", '<w:sz w:val="28"/>']],
    ["[bold, 14 pt]", ["<w:b/>", '<w:sz w:val="28"/>']],
    ["[Georgia 14 pt italic and 1F4E79]", ['w:ascii="Georgia"', "<w:i/>", '<w:sz w:val="28"/>', '<w:color w:val="1F4E79"/>']],
    ["[Georgia bold 14 pt centered]", ['w:ascii="Georgia"', "<w:b/>", '<w:sz w:val="28"/>', '<w:jc w:val="center"/>']],
    ["[underlined 12 pt before 6 pt after]", ['<w:u w:val="single"/>', 'w:before="240"', 'w:after="120"']],
    ["[bold]", ["<w:b/>"]],
  ])("%s gives each of its looks", async (typed, holds) => {
    const { exit, text, xml } = await edited("body.md", "The boats came", `${typed} The boats came`);
    expect(exit, text).toBe(0);
    const p = paraOf(xml, "boats came");
    for (const is of holds) expect(p).toContain(is);
    expect(p).not.toMatch(/w:ascii="[^"]*(?:bold|centered)/u);
    expect(paraOf(xml, "towpath is shut")).not.toContain("<w:b/>");
  });

  it("on a new line gives the line its looks", async () => {
    const { exit, text, xml } = await edited("body.md", /$/u, "\n[right-aligned italic size 9] Asked at the office.\n");
    expect(exit, text).toBe(0);
    const p = paraOf(xml, "Asked at the office.");
    for (const is of ['<w:jc w:val="right"/>', "<w:i/>", '<w:sz w:val="18"/>']) expect(p).toContain(is);
  });

  it("in a cell gives its paragraph and the cell theirs", async () => {
    const { exit, text, xml } = await edited("body.md", "| 3 |", "| [shaded DDEBF7 bold right-aligned] 3 |");
    expect(exit, text).toBe(0);
    const cellXml = (xml.match(/<w:tc>.*?<\/w:tc>/gsu) ?? []).at(-1) ?? "";
    for (const is of ['w:fill="DDEBF7"', "<w:b/>", '<w:jc w:val="right"/>', ">3<"]) expect(cellXml).toContain(is);
  });

  it("names a word of no look, and writes no font of it", async () => {
    const { exit, text, xml } = await edited("body.md", "The boats came", "[centered bold sparkly] The boats came");
    expect(exit).toBe(1);
    expect(text).toContain("sparkly");
    expect(xml).not.toContain("sparkly");
  });

  it("keeps a font whose name holds a capital Bold", async () => {
    const { exit, text, xml } = await edited("body.md", "The boats came", "[Rockwell Extra Bold 14 pt] The boats came");
    expect(exit, text).toBe(0);
    expect(paraOf(xml, "boats came")).toContain('w:ascii="Rockwell Extra Bold"');
  });
});

describe("a table's [ ] with no dots between its words", () => {
  it("sets each of them", async () => {
    const { exit, text, laid } = await edited("body.md", /⟦table/u, "[header row rows not split] ⟦table");
    expect(exit, text).toBe(0);
    expect(laid).toMatch(/rows not split.*⟦table[^⟧]* · header row/u);
  });
});

describe("a style's line with no dots between its words", () => {
  const heading = /^(#\s+Heading 1 · ).*$/mu;
  it.each([
    ["Georgia 20 bold 1F4E79 6 pt after", /Heading 1 · Georgia 20 bold · .*6 pt after.*colour 1F4E79|Heading 1 · Georgia 20 bold · colour 1F4E79 · 6 pt after/u],
    ["Georgia size 20 italic", /Heading 1 · Georgia 20 italic/u],
    ["Georgia 20, bold, 6 pt after", /Heading 1 · Georgia 20 bold · 6 pt after/u],
    ["Georgia bold 20 pt centered", /Heading 1 · Georgia 20 bold · centered/u],
  ])("`%s` gives the style each", async (typed, laid) => {
    const out = await edited("styles.md", heading, `$1${typed}`);
    expect(out.exit, out.text).toBe(0);
    expect(out.laid).toMatch(laid);
  });

  it("a size and a mark put on the end of the line go on its font, which stays", async () => {
    const file = await groynes();
    const at = join(`${file}.ao`, "styles.md");
    const font = /^#\s+Heading 1 · (\D+) \d+/mu.exec(readFileSync(at, "utf8"))?.[1] ?? "none";
    writeFileSync(at, readFileSync(at, "utf8").replace(/^(#\s+Heading 1 · .*)$/mu, "$1 · italic 18 pt"));
    const { exit, text } = await runAo(["save", file], {});
    expect(exit, text).toBe(0);
    expect(readFileSync(at, "utf8")).toMatch(new RegExp(`^#\\s+Heading 1 · ${font} 18 [a-z ]*italic`, "mu"));
  });
});
