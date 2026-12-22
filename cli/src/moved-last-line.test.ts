// The line that ends a Word body or a table cell moved up: its words take their looks, their bookmark and their
// comment to the new place, where these stayed behind on the empty paragraph that ends a body.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, withComments, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const r = (text: string, rPr = ""): string =>
  `<w:r>${rPr === "" ? "" : `<w:rPr>${rPr}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (runs: string): string => `<w:p>${runs}</w:p>`;
const DUES = `${r("Dues.", '<w:color w:val="0B7A75"/>')}<w:bookmarkStart w:id="5" w:name="fee"/>${r(" Four")}<w:bookmarkEnd w:id="5"/><w:commentRangeStart w:id="1"/>${r(" a month", "<w:caps/>")}<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>${r(".")}`;
const SAID = `<w:comment w:id="1" w:author="Ilvara Quennet" w:date="2026-12-09T10:00:00Z" w:initials="IQ"><w:p><w:r><w:annotationRef/></w:r>${r("Still so?")}</w:p></w:comment>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${p(r("Attic"))}</w:tc></w:tr></w:tbl>`;
const [NINE, CUP, WORDS] = ["The hall opens at nine.", "Bring your own cup.", "Dues. Four a month."];

/** The last line, with the ↳ lines under it, moved to the top, and the file saved. */
async function movedUp(before: string, ...args: string[]): Promise<string> {
  const file = wordFile("Hall.docx", before + p(DUES));
  withComments(file, SAID);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) => {
    const at = ls.findIndex((l) => l.includes("Dues."));
    const after = ls.findIndex((l, k) => k > at && !/^\s*↳/u.test(l));
    const cut = ls.splice(at, (after < 0 ? ls.length : after) - at);
    return [...cut, ...ls];
  });
  const saved = await runAo(["save", file, ...args], {});
  expect(saved.exit, saved.text).toBe(0);
  return file;
}
async function decide(file: string, verb: "accept" | "reject"): Promise<void> {
  editBody(file, (ls) =>
    ls.map((l) => l.replace(/^(\s*↳ your) pending (?!: all)/u, `$1 ${verb} `)),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
}
const paragraphs = (file: string): string[] =>
  [...mainXml(file).matchAll(/<w:p[ >](?:(?!<\/w:p>)[\s\S])*<\/w:p>/gu)].map((m) => m[0]);
const words = (xml: string): string => xml.replace(/<[^>]*>/gu, "");

describe("the last line of a body moved up", () => {
  it.each([
    ["under a paragraph", p(r(NINE)) + p(r(CUP)), [NINE, CUP]],
    ["under a table", p(r(NINE)) + TABLE, [NINE, "Attic"]],
  ])("directly, takes its bookmark and its comment along, %s", async (_, before, rest) => {
    const file = await movedUp(before);
    expect(paragraphs(file)[0]).toContain(DUES);
    expect(paragraphs(file).map(words).filter((t) => t !== "")).toEqual([WORDS, ...rest]);
    expect(mainXml(file).match(/<w:(?:bookmarkStart|commentReference) /gu)).toHaveLength(2);
    expect(bodyLines(file).join("\n")).toContain('on " a month": Still so?');
  });

  it("directly, leaves no empty paragraph after the paragraph that ends the body now", async () => {
    const file = await movedUp(p(r(NINE)) + p(r(CUP)));
    expect(paragraphs(file)).toEqual([p(DUES), p(r(NINE)), p(r(CUP))]);
  });

  it("directly, leaves the paragraph a bookmark from the line before ends in, with that end", async () => {
    const start = '<w:bookmarkStart w:id="8" w:name="both"/>';
    const end = '<w:bookmarkEnd w:id="8"/>';
    const file = wordFile("Hall.docx", p(r(NINE)) + p(start + r(CUP)) + p(r("Dues.") + end));
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (ls) => {
      const [line = ""] = ls.splice(
        ls.findIndex((l) => l.includes("Dues.")),
        1,
      );
      return [line, ...ls];
    });
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(paragraphs(file)).toEqual([p(r("Dues.")), p(r(NINE)), p(start + r(CUP)), p(end)]);
  });

  it("with changes tracked, is one move that Accept takes them along with", async () => {
    const file = await movedUp(p(r(NINE)) + p(r(CUP)), "--track");
    expect(bodyLines(file).filter((l) => l.includes("↳ your pending"))).toEqual([
      expect.stringMatching(/^ +↳ your pending move, .*: "Dues\. Four a month\."$/u),
    ]);
    await decide(file, "accept");
    expect(paragraphs(file)[0]).toContain(DUES);
    expect(paragraphs(file).map(words)).toEqual([WORDS, NINE, CUP, ""]);
    expect(mainXml(file)).not.toContain("w:move");
  });

  it("with changes tracked, stands where it stood after Reject", async () => {
    const file = await movedUp(p(r(NINE)) + p(r(CUP)), "--track");
    await decide(file, "reject");
    expect(paragraphs(file)).toEqual([p(r(NINE)), p(r(CUP)), p(DUES)]);
  });
});
