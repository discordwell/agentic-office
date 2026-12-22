// A style gives Latin, East Asian and complex-script letters a typeface each (w:rFonts' slots): styles.md shows each
// where the document's words are in more scripts than one, a font typed for one script changes that one alone, and one
// typed for all is the font of every letter.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { editStyles, mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, style = ""): string =>
  `<w:p>${style === "" ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const SONG = '<w:rFonts w:ascii="Cambria" w:hAnsi="Cambria" w:eastAsia="SimSun" w:cs="Cambria"/>';
const WORDS = para("这座码头在2026年有十二条船，由Quay House管理。");

/** A Word file whose document defaults name these typefaces. */
function fileWith(fonts: string, blocks = WORDS): string {
  const file = wordFile("Quay.docx", blocks);
  editStyles(file, (xml) => xml.replace(/<w:rFonts [^>]*\/>/u, fonts));
  return file;
}
const stylesOf = (file: string): string => readFileSync(join(`${file}.ao`, "styles.md"), "utf8");
const rowOf = (file: string, style = "Normal"): string =>
  stylesOf(file).split("\n").find((l) => l.includes(style)) ?? "";
/** The typefaces style `id` of the file on disk states, by slot. */
function slots(file: string, id: string): Record<string, string> {
  const own = new RegExp(`<w:style [^>]*w:styleId="${id}".*?</w:style>`, "su").exec(mainXml(file, "/word/styles.xml"))?.[0];
  const fonts = /<w:rFonts([^>]*)\/>/u.exec(own ?? "")?.[1] ?? "";
  return Object.fromEntries([...fonts.matchAll(/w:(\w+)="([^"]*)"/gu)].map((m) => [m[1] ?? "", m[2] ?? ""]));
}
/** The save of `file` with `from` in its styles.md made `to`. */
async function styled(file: string, from: string, to: string): Promise<string> {
  const text = stylesOf(file);
  expect(text).toContain(from);
  writeFileSync(join(`${file}.ao`, "styles.md"), text.replace(from, to));
  const r = await runAo(["save", file], {});
  expect(r.exit).toBe(0);
  return r.text;
}

describe("a style's line in a Word file with Chinese words", () => {
  it("names the typeface of each script, and one typed for it is that script's alone", async () => {
    const file = fileWith(SONG);
    await runAo(["open", file], {});
    expect(rowOf(file)).toContain("Normal · Latin font Cambria · East Asian font SimSun · 11 · ");
    const text = await styled(file, "East Asian font SimSun", "East Asian font KaiTi");
    expect(slots(file, "Normal")).toEqual({ eastAsia: "KaiTi" });
    expect(rowOf(file)).toContain("Normal · Latin font Cambria · East Asian font KaiTi · 11 · ");
    expect(text).toContain("face Latin font Cambria, East Asian font SimSun 11 pt → Latin font Cambria, East Asian font KaiTi 11 pt");
  });

  it("keeps their typeface where the Latin one is changed", async () => {
    const file = fileWith(SONG);
    await runAo(["open", file], {});
    await styled(file, "Latin font Cambria", "Latin font Georgia");
    expect(slots(file, "Normal")).toEqual({ ascii: "Georgia", hAnsi: "Georgia" });
    expect(rowOf(file)).toContain("Latin font Georgia · East Asian font SimSun · 11 · ");
  });

  it("gives every letter a typeface typed for all, over a theme's", async () => {
    const themed = '<w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia" w:cstheme="minorBidi"/>';
    const file = fileWith(SONG);
    editStyles(file, (xml) => xml.replace(/(<w:style [^>]*w:styleId="Normal".*?)<\/w:style>/su, `$1<w:rPr>${themed}</w:rPr></w:style>`));
    await runAo(["open", file], {});
    const row = rowOf(file);
    await styled(file, row, row.replace(/Normal · .*? · (?=1 line)/u, "Normal · SimHei 12 · "));
    expect(slots(file, "Normal")).toEqual({ ascii: "SimHei", hAnsi: "SimHei", eastAsia: "SimHei", cs: "SimHei" });
    expect(rowOf(file)).toContain("Normal · SimHei 12 · ");
  });

  it.each([
    ["font SimHei · 11", "SimHei 11"],
    ["font SimHei · 12 pt", "SimHei 12"],
    ["font SimHei 12 pt bold", "SimHei 12 bold"],
    ["font SimHei", "SimHei 11"],
    ["font SimHei, 12 pt", "SimHei 12"],
    ["SimHei · 11", "SimHei 11"],
  ])("takes a font as a line of the text names one, %s", async (typed, shown) => {
    const file = fileWith(SONG);
    await runAo(["open", file], {});
    await styled(file, "Latin font Cambria · East Asian font SimSun · 11", typed);
    expect(slots(file, "Normal")).toEqual({ ascii: "SimHei", hAnsi: "SimHei", eastAsia: "SimHei", cs: "SimHei" });
    expect(rowOf(file)).toContain(`Normal · ${shown} · `);
  });

  it("says which font is left out where one of the two is", async () => {
    const file = fileWith(SONG);
    await runAo(["open", file], {});
    writeFileSync(join(`${file}.ao`, "styles.md"), stylesOf(file).replace(" · East Asian font SimSun", ""));
    const r = await runAo(["save", file], {});
    expect(r.text).toContain('"East Asian font SimSun" is left out');
    expect(slots(file, "Normal")).toEqual({});
  });
});

describe("a heading style first given to Chinese lines set apart by hand", () => {
  it("takes the body's typeface for each script", async () => {
    const bold = '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>码头报告</w:t></w:r></w:p>';
    const file = fileWith(SONG, `${bold}${WORDS}`);
    const word = '<w:rPr><w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi" w:eastAsiaTheme="majorEastAsia" w:cstheme="majorBidi"/><w:color w:val="2F5496"/><w:sz w:val="32"/></w:rPr>';
    editStyles(file, (xml) =>
      xml.replace(/(<w:style [^>]*w:styleId="Heading1".*?)(?:<w:rPr>.*?<\/w:rPr>)?<\/w:style>/su, `$1${word}</w:style>`),
    );
    await runAo(["open", file], {});
    editBody(file, (lines) => lines.map((l) => l.replace("**码头报告**", "# **码头报告**")));
    const r = await runAo(["save", file], {});
    expect(r.exit).toBe(0);
    expect(slots(file, "Heading1")).toMatchObject({ ascii: "Cambria", hAnsi: "Cambria", eastAsia: "SimSun" });
  });
});

describe("a new Word file", () => {
  it("draws its Chinese words in the font typed for its style", async () => {
    const quay = written("Quay.docx", new Uint8Array());
    rmSync(quay);
    expect((await runAo(["new", quay], {})).exit).toBe(0);
    editBody(quay, (lines) => ["这座码头有十二条船。", ...lines.filter((l) => l.includes("end of the document"))]);
    await styled(quay, "Calibri 11", "SimHei 12");
    expect(slots(quay, "Normal")).toMatchObject({ ascii: "SimHei", eastAsia: "SimHei" });
    expect(rowOf(quay)).toContain("Normal · SimHei 12");
  });

  it("says of a heading and a table the font they have once the style's is changed in the same save", async () => {
    const quay = written("Quay.docx", new Uint8Array());
    rmSync(quay);
    expect((await runAo(["new", quay], {})).exit).toBe(0);
    editBody(quay, (lines) => [
      "# Boats",
      "",
      "The office shuts at six.",
      "",
      "| Boat | Length |",
      "| Heron | 12 m |",
      "",
      ...lines.filter((l) => l.includes("end of the document")),
    ]);
    const text = await styled(quay, "Calibri 11", "Georgia 12");
    expect(text).toContain('its cells are "Normal", Georgia, 12 pt');
    expect(text).toMatch(/Heading 1 is new to this document: Georgia 16 pt bold black, as the file defines it/u);
    expect(text).not.toMatch(/is new to this document: Calibri|"Normal", Calibri/u);
  });
});
