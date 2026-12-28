// Where a language that runs from the right may stand in the file, Word puts U+200E before the number of a reference, in
// a run of its own (w:cs). The number behind it follows its clause as any other does, and the sign stays before it.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { fld, para, run } from "./testing/toc.ts";
import { wordMadeFile } from "./testing/word-notes.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const SIGN = "\u200e";
const signed = '<w:r><w:rPr><w:cs/></w:rPr><w:t>\u200e</w:t></w:r>';
const clause = (words: string): string =>
  `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="7"/></w:numPr></w:pPr>${words}</w:p>`;
const ref = (result: string): string =>
  `${fld("begin")}<w:r><w:instrText xml:space="preserve"> REF _Ref3 \\r \\h </w:instrText></w:r>${fld("separate")}${result}${fld("end")}`;

function boatRules(result: string): string {
  return wordMadeFile(
    "Boat rules.docx",
    [
      clause(run("Oars are dried after use.")),
      clause(run("A boat is booked a day before.")),
      clause(`<w:bookmarkStart w:id="1" w:name="_Ref3"/>${run("The keys hang in the loft.")}<w:bookmarkEnd w:id="1"/>`),
      para("Who keeps the keys is told in the porch."),
      `<w:p>${run("A lost key is paid for as clause ")}${ref(result)}${run(" says.")}</w:p>`,
    ].join(""),
    {
      numbering: {
        abstracts:
          '<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="multilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum>',
        nums: '<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num>',
      },
    },
  );
}

/** The words of the reference's result as the file has them, those struck left out, a bar between its runs. */
const shownIn = (file: string): string => {
  const line = /REF _[^ ]*.*?fldCharType="end"/su.exec(mainXml(file))?.[0] ?? "";
  return [...line.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu)].map((m) => m[1]).join("|");
};

for (const [name, result, now] of [
  ["in a run of its own", `${signed}${run("3")}`, `${SIGN}|4`],
  ["in the number's run", run(`${SIGN}3`), `${SIGN}4`],
  ["on both sides of it", `${signed}${run("3")}${signed}`, `${SIGN}|4|${SIGN}`],
] as const)
  for (const mode of [[], ["--track"]])
    it(`a reference's number follows its clause with the sign ${name}${mode.length > 0 ? ", tracked" : ""}`, async () => {
      const file = boatRules(result);
      expect((await runAo(["open", file, ...mode], {})).exit).toBe(0);
      editBody(file, inserted("Oars are dried", "- Life jackets are worn."));
      const out = await runAo(["save", file], {});
      expect(out.exit, out.text).toBe(0);
      expect(shownIn(file)).toBe(now);
      expect(out.text).not.toContain("left");
    });

it("a number typed for another clause goes behind the sign", async () => {
  const file = boatRules(`${signed}${run("3")}`);
  await runAo(["open", file], {});
  editBody(file, (lines) => lines.map((l) => l.replace(`"${SIGN}3"`, '"2"')));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  expect(shownIn(file)).toBe(`${SIGN}|2`);
});
