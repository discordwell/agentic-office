// An empty line that holds only a section break, in a heading's style or a list: it takes no number, so the headings,
// the items and the contents after it count as Word counts them.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { fld, run } from "./testing/toc.ts";
import { wordMadeFile } from "./testing/word-notes.ts";

afterEach(removeCopies);

const NUMBERING = {
  abstracts:
    '<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="multilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum>',
  nums: '<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num>',
};
const item = (words: string, more = ""): string =>
  `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="7"/></w:numPr>${more}</w:pPr>${words}</w:p>`;
const BREAK = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const ref = `${fld("begin")}<w:r><w:instrText xml:space="preserve"> REF _Ref3 \\r \\h </w:instrText></w:r>${fld("separate")}${run("2")}${fld("end")}`;
const LAST = `${item(`<w:bookmarkStart w:id="1" w:name="_Ref3"/>${run("The keys hang in the loft.")}<w:bookmarkEnd w:id="1"/>`)}<w:p>${run("A lost key is paid for as clause ")}${ref}${run(" says.")}</w:p>`;
const labels = (file: string): (string | undefined)[] => bodyLines(file).flatMap((l) => (l.includes("⟨") ? [/⟨([^⟩]*)⟩/u.exec(l)?.[1]] : []));

it("an empty item that ends a section is not counted, and one with words is", async () => {
  const empty = wordMadeFile("Boat rules.docx", item(run("Oars are dried.")) + item("", BREAK) + LAST, { numbering: NUMBERING });
  await runAo(["open", empty], {});
  expect(labels(empty)).toEqual(["1.", "2."]);
  const worded = wordMadeFile("Boat rules.docx", item(run("Oars are dried.")) + item(run("The gig is washed."), BREAK) + LAST, { numbering: NUMBERING });
  await runAo(["open", worded], {});
  expect(labels(worded)).toEqual(["1.", "2.", "3."]);
});

it("a reference to a clause behind such a break keeps the number Word shows, and moves on by one with a new clause", async () => {
  const file = wordMadeFile("Boat rules.docx", item(run("Oars are dried.")) + item("", BREAK) + LAST, { numbering: NUMBERING });
  await runAo(["open", file], {});
  const save = async (edit: (l: string) => string[]): Promise<string> => {
    editBody(file, (ls) => ls.flatMap(edit));
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    return bodyLines(file).join("\n");
  };
  expect(await save((l) => [l.replace("are dried", "are oiled")])).toContain('clause ⟦field REF: "2"⟧ says.');
  expect(await save((l) => (l.includes("are oiled") ? [l, "- The gig is washed."] : [l]))).toContain('clause ⟦field REF: "3"⟧ says.');
});
