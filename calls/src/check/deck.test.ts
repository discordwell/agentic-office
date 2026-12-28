// check, of a deck: what the show leaves out and what the file holds beside, by its slides and lines, as data.
import { box } from "@agentic-office/bench/generator/pptx";
import { expect, test } from "vitest";
import { change, check, read, type Held } from "../index.ts";
import { deckOf, harbour, textBox, title } from "../testing/deck.ts";
import { over, related } from "../testing/over.ts";

async function of<K extends Held["kind"]>(file: Uint8Array, kind: K): Promise<Extract<Held, { kind: K }>[]> {
  const r = await check(file);
  if (!r.ok) throw new Error(r.refused[0]?.said);
  expect(r.format).toBe("deck");
  return r.holds.filter((h): h is Extract<Held, { kind: K }> => h.kind === kind);
}
async function lineOf(file: Uint8Array, find: string): Promise<string> {
  const r = await read(file, { find });
  return (r.ok ? r.lines[0]?.line : undefined) ?? "";
}

test("a hidden slide, a speaker's notes and boxes that the show does not reach are told", async () => {
  const plan = harbour();
  expect((await of(plan, "hidden")).map((h) => [h.what, h.text])).toEqual([["slide", "Fees by boat"], ["notes", "Say why the fees rise.\nThank the crew."]]);
  const beside = deckOf([{ layout: "Title Only", pieces: [title("Fees"), { ...textBox("Aside", 2, "We would take 20"), box: box(20, 2, 3, 1) }, textBox("Seen", 4, "Ask at the gate"), textBox("Gone", 5, "Old fee: 25")] }]);
  const file = over(beside, { "/ppt/slides/slide1.xml": (xml) => xml.replace('name="Gone"', 'name="Gone" hidden="1"') });
  expect((await of(file, "hidden")).map((h) => [h.what, h.text, h.lines.length])).toEqual([["shape", "We would take 20", 1], ["shape", "Old fee: 25", 1]]);
});

const OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';

test("comments stand on their slide or box with their answers, as PowerPoint writes them now and as it did before", async () => {
  const two = deckOf([{ layout: "Title Only", pieces: [title("Fees")] }, { layout: "Title Only", pieces: [title("Berths")] }]);
  const modern = "http://schemas.microsoft.com/office/powerpoint/2018/8/main";
  const words = (text: string): string => `<p188:txBody><a:bodyPr/><a:p><a:r><a:t>${text}</a:t></a:r></a:p></p188:txBody>`;
  const file = over(two, {
    "/ppt/_rels/presentation.xml.rels": related(`<Relationship Id="rIdA" Type="${OFFICE}/commentAuthors" Target="commentAuthors.xml"/><Relationship Id="rIdB" Type="http://schemas.microsoft.com/office/2018/10/relationships/authors" Target="authors.xml"/>`),
    "/ppt/commentAuthors.xml": `<p:cmAuthorLst ${NS}><p:cmAuthor id="0" name="Karl Wren" initials="KW" lastIdx="1" clrIdx="0"/><p:cmAuthor id="1" name="Ann Lark" initials="AL" lastIdx="1" clrIdx="1"/></p:cmAuthorLst>`,
    "/ppt/authors.xml": `<p188:authorLst xmlns:p188="${modern}"><p188:author id="{T}" name="Tove Berg"/></p188:authorLst>`,
    "/ppt/slides/_rels/slide1.xml.rels": related(`<Relationship Id="rIdC" Type="${OFFICE}/comments" Target="../comments/comment1.xml"/>`),
    "/ppt/comments/comment1.xml": `<p:cmLst ${NS}><p:cm authorId="0" dt="2027-03-01T09:00:00" idx="1"><p:pos x="1" y="1"/><p:text>From May?</p:text></p:cm><p:cm authorId="1" dt="2027-03-02T09:00:00" idx="1"><p:pos x="1" y="1"/><p:text>From June.</p:text><p:extLst><p:ext uri="{C}"><p15:threadingInfo xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main"><p15:parentCm authorId="0" idx="1"/></p15:threadingInfo></p:ext></p:extLst></p:cm></p:cmLst>`,
    "/ppt/slides/_rels/slide2.xml.rels": related('<Relationship Id="rIdC" Type="http://schemas.microsoft.com/office/2018/10/relationships/comments" Target="../comments/modernComment_1.xml"/>'),
    "/ppt/comments/modernComment_1.xml": `<p188:cmLst xmlns:p188="${modern}" ${NS}><p188:cm id="{1}" authorId="{T}" status="resolved" created="2027-03-03T09:00:00.000"><ac:deMkLst xmlns:ac="http://schemas.microsoft.com/office/drawing/2013/main/command"><ac:spMk id="2"/></ac:deMkLst><p188:replyLst><p188:reply id="{2}" authorId="{T}" created="2027-03-04T09:00:00.000">${words("Done.")}</p188:reply></p188:replyLst>${words("Bigger")}</p188:cm></p188:cmLst>`,
  });
  const r = await read(file, { slide: 1 });
  expect(await of(file, "comment")).toMatchObject([
    { author: "Karl Wren", date: "2027-03-01T09:00:00", text: "From May?", settled: false, answers: [{ author: "Ann Lark", text: "From June." }], lines: [r.ok ? r.lines[0]?.line : ""] },
    { author: "Tove Berg", text: "Bigger", settled: true, answers: [{ author: "Tove Berg", text: "Done." }], lines: [await lineOf(file, "Berths")] },
  ]);
  expect((await of(file, "name")).filter((h) => h.as === "person")).toEqual([]);
});

test("an empty placeholder and a mark in brackets are places to fill in", async () => {
  const file = deckOf([{ layout: "Title Only", pieces: [title("")] }, { layout: "Title Only", pieces: [title("Offer to [Client]")] }]);
  expect((await of(file, "open_place")).map((h) => [h.name, h.place, h.mark, h.lines])).toEqual([["title", "field", "", [expect.any(String)]], ["Client", "typed", "[Client]", [await lineOf(file, "Offer to")]]]);
});

test("a link's words in a deck are no place to fill in, and a place in bold has its own name", async () => {
  const file = deckOf([{ layout: "Title Only", pieces: [title("Offer"), textBox("Terms", 2, "See our terms")] }]);
  const linked = await change(file, [{ line: await lineOf(file, "See our"), text: "text box: See [our terms](https://heron.example) for [Cl**ient**]" }], { author: "Ann Lark" });
  if (!linked.ok) throw new Error(linked.refused[0]?.said);
  expect((await of(linked.file, "open_place")).map((h) => [h.name, h.mark])).toEqual([["Client", "[Client]"]]);
});

test("a link to a file and somebody who once commented are told", async () => {
  const file = over(harbour(), {
    "/ppt/slides/_rels/slide1.xml.rels": related('<Relationship Id="rIdL" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="file:///C:/Users/ann/fees.xlsx" TargetMode="External"/>'),
    "/ppt/slides/slide1.xml": (xml) => xml.replace(/(<p:cNvPr\b[^>]*name="Title 1"[^>]*?)\/>/u, '$1><a:hlinkClick xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdL"/></p:cNvPr>'),
    "/ppt/_rels/presentation.xml.rels": related('<Relationship Id="rIdA" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/commentAuthors" Target="commentAuthors.xml"/>'),
    "/ppt/commentAuthors.xml": '<p:cmAuthorLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cmAuthor id="0" name="Karl Wren" initials="KW" lastIdx="1" clrIdx="0"/></p:cmAuthorLst>',
  });
  expect(await of(file, "path")).toMatchObject([{ path: "file:///C:/Users/ann/fees.xlsx", as: "link", lines: [(await read(file, { slide: 1 }).then((r) => (r.ok ? r.lines[0]?.line : "")))] }]);
  expect((await of(file, "name")).filter((h) => h.as === "person")).toMatchObject([{ name: "Karl Wren" }]);
});
