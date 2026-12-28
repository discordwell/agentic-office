// A reference's number that a tracked save moves on and a later one of the same author moves back: it has no pending
// change then, as it says what the file said before both.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { fld, run } from "./testing/toc.ts";
import { wordMadeFile } from "./testing/word-notes.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const clause = (words: string): string =>
  `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="7"/></w:numPr></w:pPr>${words}</w:p>`;
const NUMBERING = {
  abstracts:
    '<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="multilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum>',
  nums: '<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num>',
};

it("a clause put in and taken out again leaves the reference behind it with no pending change", async () => {
  const ref = `${fld("begin")}<w:r><w:instrText xml:space="preserve"> REF _Ref3 \\r \\h </w:instrText></w:r>${fld("separate")}${run("2")}${fld("end")}`;
  const file = wordMadeFile(
    "Boat rules.docx",
    `${clause(run("Oars are dried after use."))}${clause(`<w:bookmarkStart w:id="1" w:name="_Ref3"/>${run("The keys hang in the loft.")}<w:bookmarkEnd w:id="1"/>`)}<w:p>${run("A lost key is paid for as clause ")}${ref}${run(" says.")}</w:p>`,
    { numbering: NUMBERING },
  );
  const save = async (): Promise<void> => {
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
  };
  expect((await runAo(["open", file, "--track"], {})).exit).toBe(0);
  editBody(file, inserted("Oars are dried", "- The gig is washed."));
  await save();
  expect(bodyLines(file).join("\n")).toContain('clause ⟦field REF: "3"⟧ says.');
  editBody(file, (ls) => ls.filter((l) => !l.includes("The gig is washed.")));
  await save();
  expect(bodyLines(file).join("\n")).toContain('clause ⟦field REF: "2"⟧ says.');
  expect(mainXml(file)).not.toMatch(/<w:(?:ins|del)\b/u);
});
