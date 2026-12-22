// A Word file whose Normal does not carry w:default="1", or that holds no Normal at all, as other programs write files.
// Word gives a line that names no style the look of the style named Normal all the same (LibreOffice too), so the folder
// shows Normal's look on it, and a change of the Normal line in styles.md reaches it: written on the file's Normal, or on
// one the save adds. A line of a style the file does not define has no look to change: its refusal says so, names the
// style and what to do, and holds back no other line of the save.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import {
  DEFAULT_LIMITS,
  openPackage,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const STYLES = "/word/styles.xml" as PartName;
const HEAD =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">';
const FACES =
  '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Verdana" w:hAnsi="Verdana"/><w:sz w:val="18"/></w:rPr></w:rPrDefault></w:docDefaults>';
const NORMAL =
  '<w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:after="120"/></w:pPr></w:style>';
const HEADING =
  '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="26"/></w:rPr></w:style>';

const para = (text: string, style?: string): string =>
  `<w:p>${style === undefined ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}<w:r><w:t>${text}</w:t></w:r></w:p>`;

/** An open file of a heading and these paragraphs, its styles part holding `styles`. */
async function opened(paragraphs: string, styles: string): Promise<string> {
  const file = wordFile("Skiff hire.docx", `${para("Skiff hire", "Heading1")}${paragraphs}`);
  const read = openPackage(readFileSync(file), DEFAULT_LIMITS);
  if (!read.ok) throw new Error(read.refusal.detail);
  const made = replaceParts(read.doc, [{ part: STYLES, text: `${HEAD}${styles}</w:styles>` }]);
  if (!made.ok) throw new Error(made.refusal.detail);
  writeFileSync(file, savePackage(made.doc));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  return file;
}
const stylesFile = (file: string): string => join(`${file}.ao`, "styles.md");
const lineOf = (file: string, style: string): string | undefined =>
  readFileSync(stylesFile(file), "utf8")
    .split("\n")
    .find((l) => l.includes(` ${style} · `));
const editStyles = (file: string, from: string, to: string): void => {
  const had = readFileSync(stylesFile(file), "utf8");
  expect(had).toContain(from);
  writeFileSync(stylesFile(file), had.replace(from, to));
};
/** The w:style elements of the saved file's paragraph styles that are named Normal. */
const normals = (file: string): string[] =>
  (mainXml(file, STYLES).match(/<w:style [\s\S]*?<\/w:style>/gu) ?? []).filter((s) =>
    s.includes('<w:name w:val="Normal"/>'),
  );

const TIMES = "Skiffs go out from nine.";
const SEATS = "Each skiff seats four.";
const SHAPES: readonly (readonly [string, string])[] = [
  ["name no style", para(TIMES) + para(SEATS)],
  ["name Normal", para(TIMES, "Normal") + para(SEATS, "Normal")],
  ["name Normal here and no style there", para(TIMES, "Normal") + para(SEATS)],
];

describe("a file whose Normal is not marked as the default style", () => {
  for (const [how, body] of SHAPES)
    it(`takes a change of the Normal line where its lines ${how}`, async () => {
      const file = await opened(body, `${FACES}${NORMAL}${HEADING}`);
      expect(lineOf(file, "Normal")).toMatch(/^no marker +Normal · Verdana 9 · 6 pt after · 2 lines$/u);
      editStyles(file, "Verdana 9", "Verdana 11");
      const saved = await runAo(["save", file], {});
      expect(saved.exit, saved.text).toBe(0);
      expect(saved.text).toContain("its 2 paragraphs in the body follow");
      const [normal, ...others] = normals(file);
      expect(others).toEqual([]);
      expect(normal).toContain('<w:sz w:val="22"/>');
      expect(normal).toContain('<w:spacing w:after="120"/>');
      expect(lineOf(file, "Normal")).toMatch(/Normal · Verdana 11 · 6 pt after · 2 lines$/u);
    });

  it("keeps the style it marks as the default beside a style named Normal", async () => {
    const plain =
      '<w:style w:type="paragraph" w:default="1" w:styleId="Plain"><w:name w:val="Plain"/></w:style>';
    const file = await opened(para(TIMES) + para(SEATS), `${FACES}${NORMAL}${plain}${HEADING}`);
    expect(lineOf(file, "Plain")).toMatch(/^no marker +Plain · Verdana 9 · 2 lines$/u);
  });
});

describe("a file with no Normal style", () => {
  for (const flags of [[], ["--track"]])
    it(`gains one with the look the Normal line asks for${flags.length === 0 ? "" : ", tracked"}`, async () => {
      const file = await opened(para(TIMES) + para(SEATS, "Normal"), `${FACES}${HEADING}`);
      expect(lineOf(file, "Normal")).toMatch(/^no marker +Normal · Verdana 9 · 2 lines$/u);
      editStyles(file, "Verdana 9", "Georgia 11 · 6 pt after");
      editBody(file, (ls) => ls.map((l) => l.replace("seats four", "seats five")));
      const saved = await runAo(["save", file, ...flags], {});
      expect(saved.exit, saved.text).toBe(0);
      expect(saved.text).toContain("its 2 paragraphs in the body follow");
      const [normal, ...others] = normals(file);
      expect(others).toEqual([]);
      expect(normal).toMatch(/^<w:style w:type="paragraph" w:default="1" w:styleId="Normal">/u);
      expect(normal).toMatch(/<w:pPr><w:spacing [^>]*w:after="120"[^>]*\/><\/w:pPr><w:rPr>/u);
      expect(normal).toMatch(/<w:rFonts [^>]*w:ascii="Georgia"/u);
      expect(normal).toContain('<w:sz w:val="22"/>');
      expect(lineOf(file, "Normal")).toMatch(/Normal · Georgia 11 · 6 pt after · 2 lines$/u);
      expect((await runAo(["save", file], {})).text).toContain("Nothing to save");
    });
});

describe("a look typed on the line of a style the file does not define", () => {
  it("is refused with the style, the reason and what to do, and every other line is written", async () => {
    const file = await opened(para(TIMES, "Sidebar") + para(SEATS), `${FACES}${NORMAL}${HEADING}`);
    editStyles(file, "[Sidebar]   Verdana 9", "[Sidebar]   Verdana 11");
    editStyles(file, "Heading 1 · Verdana 13", "Heading 1 · Verdana 17");
    editBody(file, (ls) => ls.map((l) => l.replace("seats four", "seats five")));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain('these lines name the style "Sidebar", which the file does not define');
    expect(saved.text).toContain("put [Normal] at the head of each and change that style's line");
    expect(mainXml(file)).toContain("Each skiff seats five.");
    expect(mainXml(file, STYLES)).toContain('<w:sz w:val="34"/>');
    expect(readFileSync(stylesFile(file), "utf8")).toContain("[Sidebar]   Verdana 11 · 1 line");
  });
});
