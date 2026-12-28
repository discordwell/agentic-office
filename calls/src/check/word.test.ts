// check, of a Word file: what it holds beside what its reader sees, each once, by its line, as data.
import { expect, test } from "vitest";
import { check, read, type Held } from "../index.ts";
import { over } from "../testing/over.ts";
import { commented, field, para, partOf, run, table, tracked, word } from "../testing/word.ts";

const held = async (file: Uint8Array): Promise<readonly Held[]> => {
  const r = await check(file);
  if (!r.ok) throw new Error(r.refused[0]?.said);
  return r.holds;
};
const of = async <K extends Held["kind"]>(file: Uint8Array, kind: K): Promise<Extract<Held, { kind: K }>[]> => (await held(file)).filter((h): h is Extract<Held, { kind: K }> => h.kind === kind);
const lineOf = async (file: Uint8Array, words: string): Promise<string | undefined> => {
  const r = await read(file, { find: words });
  return r.ok ? r.lines[0]?.line : undefined;
};
const look = (props: string, text: string): string => `<w:r><w:rPr>${props}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;

test("tracked changes are counted by their author, and comments given with their words and their line", async () => {
  const file = word(
    para(run("Boats ") + tracked("ins", 5, "and oars ") + tracked("del", 6, "only")) + para(commented(1, run("The loft is swept."))) + para(tracked("ins", 7, "A new line.")),
    { comments: { 1: "By whom?" } },
  );
  expect(await of(file, "tracked")).toMatchObject([{ author: "Tove Berg", count: 3, lines: [await lineOf(file, "Boats"), await lineOf(file, "A new line")] }]);
  expect(await of(file, "comment")).toEqual([
    { kind: "comment", author: "Tove Berg", date: "2027-03-01T09:00:00Z", text: "By whom?", settled: false, answers: [], count: 1, lines: [await lineOf(file, "swept")], said: 'A comment by Tove Berg is open: "By whom?".' },
  ]);
});

test("places nobody has filled in are named, by a mark, a merge field or a row of dots, and a list of contents' dots are none", async () => {
  const file = word(para(run("For [Client], signed: ............")) + para(run("Berth ") + field("MERGEFIELD Berth", "«Berth»")) + para(run("Client: [Client]")) + para(run("Rules ........ 12")));
  expect((await of(file, "open_place")).map((h) => [h.name, h.place, h.mark, h.count])).toEqual([["Client", "typed", "[Client]", 2], ["Berth", "merge", "«Berth»", 1], ["signed", "typed", "....", 1]]);
});

test("a place of low lines in brackets is told once, by the words before it as read tells it, and gives a row of dots beside it no name", async () => {
  const held = await of(word(para(run("[____] and [____] Name: [......]. Day: ______"))), "open_place");
  expect(held.map((h) => [h.name, h.mark, h.count])).toEqual([["", "[____]", 1], ["and", "[____]", 1], ["Name", "[....]", 1], ["Day", "____", 1]]);
});

test("words in guillemets are told as a place or a quotation, and a sentence quoted is not told", async () => {
  const said = "He said that he would come on Monday, and the others with him.";
  const held = await of(word(para(run(`Pay «The sum» to «[Client]». «${said}»`)) + para(run("«The sum»"))), "open_place");
  expect(held.map((h) => [h.name, h.count, h.sure])).toEqual([["The sum", 2, false], ["Client", 1, true]]);
  expect(held[0]?.said).toBe("«The sum» in 2 places may be a place to fill in that is still open, or a quotation.");
});

test("hidden words and rows are told with what they say", async () => {
  const file = word(para(run("The fee is 27.") + look("<w:vanish/>", " We would take 20.")) + table([["Boat"], ["Gig 4"]]).replace("<w:tr><w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/></w:tcPr><w:p><w:r><w:t xml:space=\"preserve\">Gig 4", "<w:tr><w:trPr><w:hidden/></w:trPr><w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/></w:tcPr><w:p><w:r><w:t xml:space=\"preserve\">Gig 4") + para(run("End")));
  expect((await of(file, "hidden")).map((h) => [h.what, h.text])).toEqual([["words", " We would take 20."], ["rows", "Gig 4"]]);
});

test("the people and paths that a file names, and a part that nothing shows", async () => {
  const plain = word(para(run("Rules")), { links: { rIdL: "file:///C:/Users/ann/fees.docx", rIdW: "https://heron.example" }, rels: '<Relationship Id="rIdCore" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' });
  const linked = over(plain, { "/word/document.xml": partOf(plain).replace("<w:p>", '<w:p><w:hyperlink r:id="rIdL"><w:r><w:t>Fees</w:t></w:r></w:hyperlink><w:hyperlink r:id="rIdW"><w:r><w:t>Web</w:t></w:r></w:hyperlink>') });
  const core = '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>Karl Wren</dc:creator><dc:title>Hire of boats</dc:title></cp:coreProperties>';
  const file = over(linked, { "/docProps/core.xml": core, "/word/header9.xml": '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>Old client Ltd</w:t></w:r></w:p></w:hdr>' });
  expect(await of(file, "name")).toMatchObject([{ name: "Karl Wren", as: "author" }]);
  expect(await of(file, "property")).toMatchObject([{ name: "title", value: "Hire of boats" }]);
  expect(await of(file, "path")).toMatchObject([{ path: "file:///C:/Users/ann/fees.docx", as: "link", lines: [await lineOf(file, "Rules")] }]);
  expect(await of(file, "left_in_file")).toMatchObject([{ in: "word/header9.xml", text: "Old client Ltd" }]);
});

test("a plain file holds nothing of the kind", async () => {
  expect(await held(word(para(run("The loft is swept weekly."))))).toEqual([]);
});
