// A line of a Word file's text that says word for word what the header or footer of its pages says: ao check names it
// where it stands among the text, and says nothing of a title that a running head repeats, nor of a name.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { wordFile, wordFileWithParts, type StoryPart } from "./testing/word.ts";

afterEach(removeCopies);

const para = (t: string, props = ""): string => `<w:p>${props === "" ? "" : `<w:pPr>${props}</w:pPr>`}<w:r>${t.split("\t").map((s) => `<w:t xml:space="preserve">${s}</w:t>`).join("<w:tab/>")}</w:r></w:p>`;
const HEAD = "BRACKEN CHOIR\tfounded 1951\tTannery Loft";
const AGAIN = "BRACKEN CHOIR  founded 1951 Tannery Loft";
const TEXT = "We meet on the first Monday of March at seven in the evening, in the small room.";
const letter = (...more: string[]): string => ["To all members", TEXT, "Ysanne Quill"].map((t) => para(t)).join("") + more.join("");

async function said(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => /every page shows/u.test(l));
}

it("names the head of the pages where it stands again as a line under the text, and the foot too", async () => {
  expect(await said(wordFile("Letter.docx", letter(para(AGAIN)), para(HEAD)))).toEqual([
    '- the text ("BRACKEN CHOIR founded 1951 Tannery Loft"): this line stands in the header already, which every page shows, and is printed once more here. Take it out of the text.',
  ]);
  const foot: StoryPart[] = [{ id: "rIdF", file: "footer1.xml", kind: "footer", blocks: para("Registered charity 000000") }];
  const refers = '<w:sectPr><w:footerReference w:type="default" r:id="rIdF"/><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>';
  expect(await said(wordFileWithParts("Letter.docx", letter(para("Registered charity 000000")) + refers, foot))).toEqual([
    expect.stringContaining('the text ("Registered charity 000000"): this line stands in the footer already'),
  ]);
});

it("names a head of several lines that stands again as as many, and none of its lines alone", async () => {
  const head = ["Bracken Choir", "founded 1951", "Tel. 01632 960001"].map((t) => para(t)).join("");
  expect(await said(wordFile("Letter.docx", letter(head), head))).toEqual([
    '- the text ("Bracken Choir"): this line and the next 2 stand in the header already, which every page shows, and are printed once more here. Take them out of the text.',
  ]);
  expect(await said(wordFile("Letter.docx", letter(para("Tel. 01632 960001")), head))).toEqual([]);
  expect(await said(wordFile("Letter.docx", letter(para("Bracken Choir"), para("Tel. 01632 960001")), head))).toEqual([]);
});

it("says nothing of a line that stood there before", async () => {
  const [old, now] = [wordFile("Letter.docx", letter(para(AGAIN)), para(HEAD)), wordFile("Letter.docx", letter(para("PS: bring a lamp."), para(AGAIN)), para(HEAD))];
  expect(await said(now, old)).toEqual([]);
  expect(await said(now, wordFile("Letter.docx", letter(), para(HEAD)))).toHaveLength(1);
});

it("leaves the choice where the line was put into a letter that was there, and not where a letter was made anew from it", async () => {
  const old = wordFile("Letter.docx", letter(), para(HEAD));
  expect(await said(wordFile("Letter.docx", letter(para(AGAIN)), para(HEAD)), old)).toEqual([
    '- the text ("BRACKEN CHOIR founded 1951 Tannery Loft"): this line stands in the header already, which every page shows, and is printed once more here. Take it out of the text, unless it was asked for there.',
  ]);
  const anew = ["To Ann Teal", "Your gig is ready, and the key to the loft hangs in the office behind the door.", "Karl Wren"].map((t) => para(t)).join("");
  expect(await said(wordFile("Letter.docx", anew + para(AGAIN), para(HEAD)), old)).toEqual([expect.stringMatching(/Take it out of the text\.$/u)]);
});

it("says nothing of a title that the running head repeats, wherever it stands", async () => {
  const title = "Survey of the old mill 2031";
  for (const body of [
    para(title) + letter(),
    para("Bracken Trust") + para(title) + letter(),
    letter(para(title, '<w:pStyle w:val="Title"/>')),
    letter(para(title, '<w:pStyle w:val="Heading1"/>')),
    letter(para(title, "<w:pageBreakBefore/>")),
    letter('<w:p><w:r><w:br w:type="page"/></w:r></w:p>', para(title)),
  ])
    expect(await said(wordFile("Survey.docx", body, para(title)))).toEqual([]);
  expect(await said(wordFile("Survey.docx", letter(para(title)), para(title)))).toHaveLength(1);
});

it("says nothing of a name under a signature, of a line that was to be given, or in a table", async () => {
  expect(await said(wordFile("Letter.docx", letter(para("Bracken Choir")), para("BRACKEN CHOIR")))).toEqual([]);
  expect(await said(wordFile("Letter.docx", letter(para("Friends of the Tannery")), para("Friends of the Tannery")))).toEqual([]);
  expect(await said(wordFile("Letter.docx", letter(para("The line at the head of our paper reads:"), para(AGAIN)), para(HEAD)))).toEqual([]);
  expect(await said(wordFile("Letter.docx", letter(`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr><w:tc>${para(AGAIN)}</w:tc></w:tr></w:tbl>`, para("End")), para(HEAD)))).toEqual([]);
});

it("says nothing where the first page has a head of its own, which the line may be for the others", async () => {
  const heads: StoryPart[] = [
    { id: "rIdA", file: "header1.xml", kind: "header", blocks: para(HEAD) },
    { id: "rIdB", file: "header2.xml", kind: "header", blocks: para("Page two and on, to all members") },
  ];
  const refers = '<w:sectPr><w:headerReference w:type="first" r:id="rIdA"/><w:headerReference w:type="default" r:id="rIdB"/><w:pgSz w:w="11906" w:h="16838"/><w:titlePg/></w:sectPr>';
  expect(await said(wordFileWithParts("Letter.docx", letter(para(AGAIN)) + refers, heads))).toEqual([]);
});
