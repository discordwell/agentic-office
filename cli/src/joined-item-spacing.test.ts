// Paragraphs written as items of a list beside them, in one save with new items of that list: each takes the
// properties a new item there gets, so a list whose List Paragraph gives no contextual spacing keeps one spacing,
// none of its items closer than the others.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { otherTool, para } from "./testing/lists.ts";
import { mainXml, withStyles } from "./testing/word.ts";

afterEach(removeCopies);

const LIST_PARAGRAPH =
  '<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="34"/><w:qFormat/><w:pPr><w:ind w:left="720"/></w:pPr></w:style>';
const ITEM = '<w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="30"/></w:numPr>';
const BULLETS =
  '<w:abstractNum w:abstractNumId="30"><w:multiLevelType w:val="hybridMultilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>';

/** A hive check: two bullets in List Paragraph, which here has no contextual spacing, then three Normal paragraphs. */
function hiveCheck(): string {
  const file = otherTool(
    "hive.docx",
    [
      para("Hive check, week four:"),
      para("Brood sits on six frames.", ITEM),
      para("Pollen comes in on every board.", ITEM),
      para("Mite counts fell below two."),
      para("Wax moth signs: none."),
      para("Nectar flow starts soon."),
    ].join(""),
    BULLETS,
    '<w:num w:numId="30"><w:abstractNumId w:val="30"/></w:num>',
  );
  withStyles(file, LIST_PARAGRAPH);
  return file;
}

/** Each paragraph of the list's items: its words, and its properties as written, revision marks aside. */
function items(file: string): { words: string; pPr: string }[] {
  return [...mainXml(file).matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)]
    .map((m) => m[0])
    .filter((p) => p.includes('<w:numId w:val="30"/>'))
    .map((p) => ({
      words: [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu)].map((t) => t[1]).join(""),
      pPr: (/<w:pPr>([\s\S]*?)<\/w:pPr>/u.exec(p)?.[1] ?? "")
        .replace(/<w:pPrChange[\s\S]*?<\/w:pPrChange>/gu, "")
        .replace(/<w:rPr>[\s\S]*?<\/w:rPr>/gu, ""),
    }));
}

describe("paragraphs made items of the list beside them", () => {
  it.each([["direct"], ["tracked"]])(
    "take the properties a new item of that list gets, and no spacing of their own (%s)",
    async (mode) => {
      const file = hiveCheck();
      expect((await runAo(["open", file, ...(mode === "tracked" ? ["--track"] : [])], {})).exit).toBe(0);
      editBody(file, (lines) =>
        inserted(
          "Wax moth signs",
          "- Swarm cells: none seen.",
        )(
          inserted(
            "Brood sits",
            "- Smoker fuel runs low.",
          )(lines.map((l) => l.replace(/^(\{[0-9a-z]{6}\} )(Mite|Wax)/u, "$1- $2"))),
        ),
      );
      const saved = await runAo(["save", file], {});
      expect(saved.exit, saved.text).toBe(0);
      expect(items(file)).toEqual(
        [
          "Brood sits on six frames.",
          "Smoker fuel runs low.",
          "Pollen comes in on every board.",
          "Mite counts fell below two.",
          "Wax moth signs: none.",
          "Swarm cells: none seen.",
        ].map((words) => ({ words, pPr: ITEM })),
      );
    },
  );
});
