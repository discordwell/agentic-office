// A colleague's pending clause accepted or rejected changes the numbers of the clauses after it, and those of captions.
// The references to them follow in that save, as Word shows them once its fields are updated, and they stand as the
// decision does: in a tracked folder too they leave no pending change. Word leaves a field on the number it had, so one
// may still show what its clause was before the pending change.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { fld, para, run } from "./testing/toc.ts";
import { wordMadeFile } from "./testing/word-notes.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const by = (id: number): string => `w:id="${id}" w:author="Ines Ode" w:date="2026-05-04T09:00:00Z"`;
const put = (id: number, inner: string): string => `<w:ins ${by(id)}>${inner}</w:ins>`;
const struck = (id: number, words: string): string => `<w:del ${by(id)}><w:r><w:delText>${words}</w:delText></w:r></w:del>`;
const field = (instr: string, result: string): string =>
  `${fld("begin")}<w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r>${fld("separate")}${result}${fld("end")}`;
const clause = (words: string, mark = ""): string =>
  `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="7"/></w:numPr>${mark === "" ? "" : `<w:rPr>${mark}</w:rPr>`}</w:pPr>${words}</w:p>`;
const OARS = "Oars are dried after use.";
const added = clause(put(41, run(OARS)), `<w:ins ${by(42)}/>`);
const gone = clause(struck(43, OARS), `<w:del ${by(44)}/>`);
const NUMBERING = {
  abstracts:
    '<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="multilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum>',
  nums: '<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num>',
};
const boatRules = (first: string, shown: string): string =>
  wordMadeFile(
    "Boat rules.docx",
    `${first}${clause(`<w:bookmarkStart w:id="1" w:name="_Ref3"/>${run("The keys hang in the loft.")}<w:bookmarkEnd w:id="1"/>`)}<w:p>${run("A lost key is paid for as clause ")}${field("REF _Ref3 \\r \\h", shown)}${run(" says.")}</w:p>`,
    { numbering: NUMBERING },
  );

/** What each field of that name shows, its struck text left out. */
const shownBy = (file: string, name: string): string[] =>
  [...mainXml(file).matchAll(new RegExp(`${name} .*?fldCharType="end"`, "gsu"))].map((m) =>
    [...m[0].matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu)].map((t) => t[1]).join(""),
  );
async function decided(file: string, choice: "accept" | "reject", mode: readonly string[] = []): Promise<string> {
  expect((await runAo(["open", file, ...mode], {})).exit).toBe(0);
  editBody(file, (lines) => lines.map((l) => l.replace("↳ pending ", `↳ ${choice} `)));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return out.text;
}

describe("a reference's number, once a clause before its own is decided", () => {
  for (const [name, first, shown, choice, now] of [
    ["an added clause is rejected", added, run("2"), "reject", "1"],
    ["an added clause is accepted, the reference still on the number before it", added, run("1"), "accept", "2"],
    ["a struck clause is accepted as gone, the reference still on the number before that", gone, run("2"), "accept", "1"],
    ["a struck clause is kept, the reference on the number without it", gone, run("1"), "reject", "2"],
    ["a struck clause is accepted as gone with the colleague's own new number", gone, struck(45, "2") + put(46, run("1")), "accept", "1"],
    ["an added clause is rejected with the colleague's own new number", added, struck(45, "1") + put(46, run("2")), "reject", "1"],
  ] as const)
    for (const mode of [[], ["--track"]])
      it(`${name}${mode.length > 0 ? ", in a tracked folder" : ""}`, async () => {
        const file = boatRules(first, shown);
        await decided(file, choice, mode);
        expect(shownBy(file, "REF")).toEqual([now]);
        expect(mainXml(file)).not.toMatch(/<w:(?:ins|del)\b/u);
      });
});

it("the captions after one that is rejected are counted without it, and the receipt names their lines", async () => {
  const caption = (words: string, shown: string): string =>
    `${run("Figure ")}${field("SEQ Figure \\* ARABIC", run(shown))}${run(`: ${words}`)}`;
  const file = wordMadeFile(
    "Boat rules.docx",
    `<w:p>${caption("The jetty", "1")}</w:p><w:p><w:pPr><w:rPr><w:ins ${by(47)}/></w:rPr></w:pPr>${put(48, caption("The loft", "2"))}</w:p>${para("The slip lies behind it.")}<w:p>${caption("The slip", "3")}</w:p>`,
    {},
  );
  const text = await decided(file, "reject", ["--track"]);
  expect(shownBy(file, "SEQ")).toEqual(["1", "2"]);
  expect(text).toMatch(/Figure ⟦field SEQ: "2"⟧: The slip/u);
  expect(mainXml(file)).not.toMatch(/<w:(?:ins|del)\b/u);
});
