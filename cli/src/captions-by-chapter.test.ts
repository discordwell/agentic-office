// Captions numbered by chapter, "Figure 2-1", as Word writes them: a STYLEREF field shows the number of the heading over
// the caption and a SEQ field counts anew under each. A save keeps both as Word counts them where a caption or a
// chapter comes or goes, with the references to them, and a caption typed on a new line takes both fields.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { begin, fld, para, run } from "./testing/toc.ts";
import { mainXml } from "./testing/word.ts";
import { wordMadeFile } from "./testing/word-notes.ts";

afterEach(removeCopies);

const NUMBERING = {
  abstracts: `<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="multilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="Chapter %1."/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum>`,
  nums: '<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num>',
};
const chapter = (words: string): string =>
  `<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="7"/></w:numPr></w:pPr>${run(words)}</w:p>`;
const field = (code: string, shown: string): string => `${begin(` ${code} `)}${run(shown)}${fld("end")}`;
let id = 0;
/** The caption "Figure 2-1: words" and a line that refers to it. */
function figure(of: string, k: number, words: string): string {
  const mark = `_Ref80${++id}`;
  const number = `${field("STYLEREF 1 \\s", of)}${run("-")}${field("SEQ Figure \\* ARABIC \\s 1", `${k}`)}`;
  return `<w:p><w:pPr><w:pStyle w:val="Caption"/></w:pPr><w:bookmarkStart w:id="${id}" w:name="${mark}"/>${run("Figure ")}${number}<w:bookmarkEnd w:id="${id}"/>${run(`: ${words}`)}</w:p><w:p>${run("See ")}${field(`REF ${mark} \\h`, `Figure ${of}-${k}`)}${run(".")}</w:p>`;
}
const river = (second = "2", tail = ""): string =>
  wordMadeFile(
    "River.docx",
    [chapter("The quay"), figure("1", 1, "The steps"), chapter("The slip"), figure(second, 1, "The rails"), figure(second, 2, "The winch"), tail].join(""),
    { numbering: NUMBERING },
  );

const numbered = (file: string): string[] =>
  bodyLines(file)
    .map((l) => l.replace(/^\{\w+\} (?:\[[^\]]*\] )?/u, "").replace(/⟦field \w+[^:]*: "([^"]*)"⟧/gu, "$1"))
    .filter((l) => /^(?:Figure|See)/u.test(l));
async function saved(file: string, edit: (body: string[]) => string[], ...how: string[]): Promise<string> {
  await runAo(["open", file, ...how], {});
  editBody(file, edit);
  const out = await runAo(["save", file], { PATH: "" });
  expect(out.exit, out.text).toBe(0);
  return out.text;
}
const over = (words: string, ...more: readonly string[]) => (body: string[]): string[] =>
  body.flatMap((l) => (l.includes(words) ? [...more, l] : [l]));

const COUNTED = [
  "Figure 1-1: The steps", "See Figure 1-1.", "Figure 2-1: The cradle", "Figure 2-2: The rails", "See Figure 2-2.",
  "Figure 2-3: The winch", "See Figure 2-3.",
];

describe("captions numbered by chapter", () => {
  it("count on in their chapter after a new one, typed as its fields or as words", async () => {
    const fields = 'Figure ⟦field STYLEREF: "2"⟧-⟦field SEQ: "1"⟧: The cradle';
    for (const line of [fields, "Figure 2-1: The cradle", "Figure 2-3: The cradle"])
      for (const how of [[], ["--track"]]) {
        const file = river();
        const text = await saved(file, over(": The rails", `[Caption] ${line}`), ...how);
        expect(numbered(file)).toEqual(COUNTED);
        expect(text).toContain("Figure 2-1 to Figure 2-2, are now Figure 2-2 to Figure 2-3.");
        expect(mainXml(file).match(/STYLEREF 1 \\s/gu)).toHaveLength(4);
        expect(mainXml(file).includes("<w:del ")).toBe(how.length > 0);
      }
  });

  it("are led to by a reference typed with one, though an old one had its number", async () => {
    const file = river();
    await saved(file, over(": The rails", "The cradle is in Figure 2-1.", "[Caption] Figure 2-1: The cradle"));
    expect(mainXml(file)).toMatch(/The cradle is in <\/w:t><\/w:r>(?:(?!<\/w:p>).)* REF _Ref\d+ \\h (?:(?!<\/w:p>).)*>Figure 2-1</su);
    const name = /The cradle is in (?:(?!<\/w:p>).)* REF (_Ref\d+) /su.exec(mainXml(file))?.[1] ?? "";
    expect(new RegExp(`w:name="${name}"/>(?:(?!</w:p>).)*: The cradle<`, "su").test(mainXml(file))).toBe(true);
  });

  it("are named where the text still gives the old number of one as words", async () => {
    const text = await saved(river("2", para("The rope in Figure 2-2 is new.")), over(": The rails", "[Caption] Figure 2-1: The cradle"));
    expect(text).toContain('"Figure 2-2" names "The winch", which has another number now. Write "Figure 2-3" there.');
  });

  it("follow their chapter's number where a chapter comes before it or goes", async () => {
    const more = river();
    await saved(more, (body) => {
      const head = body.find((l) => l.includes("The slip")) ?? "";
      return over("The slip", head.replace(/^\{\w+\} /u, "").replace("The slip", "The ferry"), "The ferry goes at noon.")(body);
    });
    expect(numbered(more).slice(2)).toEqual(["Figure 3-1: The rails", "See Figure 3-1.", "Figure 3-2: The winch", "See Figure 3-2."]);
    const fewer = river();
    await saved(fewer, (body) => body.filter((l) => !/The quay|The steps|See .*1-1/u.test(l)));
    expect(numbered(fewer)).toEqual(["Figure 1-1: The rails", "See Figure 1-1.", "Figure 1-2: The winch", "See Figure 1-2."]);
  });

  it("stay as they are where the file's own chapters were not as Word counts them", async () => {
    const file = river("7");
    await saved(file, over(": The rails", 'Figure ⟦field STYLEREF: "7"⟧-⟦field SEQ: "1"⟧: The cradle'));
    expect(numbered(file).filter((l) => l.startsWith("Figure"))).toEqual([
      "Figure 1-1: The steps", "Figure 7-1: The cradle", "Figure 7-2: The rails", "Figure 7-3: The winch",
    ]);
  });
});
