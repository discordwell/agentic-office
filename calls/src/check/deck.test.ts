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

test("comments stand on their line, and an empty placeholder and a mark in brackets are places to fill in", async () => {
  const file = deckOf([{ layout: "Title Only", pieces: [title("")] }, { layout: "Title Only", pieces: [title("Offer to [Client]")] }]);
  const line = await lineOf(file, "Offer to");
  const noted = await change(file, [{ line, comment: "Which one?" }], { author: "Tove Berg", now: new Date("2027-03-01T09:00:00Z") });
  if (!noted.ok) throw new Error(noted.refused[0]?.said);
  expect(await of(noted.file, "comment")).toMatchObject([{ author: "Tove Berg", text: "Which one?", settled: false, answers: [], lines: [await lineOf(noted.file, "Offer to")] }]);
  expect((await of(noted.file, "open_place")).map((h) => [h.name, h.place, h.mark])).toEqual([["title", "field", ""], ["Client", "typed", "[Client]"]]);
});

test("a link to a file and somebody who once commented are told", async () => {
  const file = over(harbour(), {
    "/ppt/slides/_rels/slide1.xml.rels": related('<Relationship Id="rIdL" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="file:///C:/Users/ann/fees.xlsx" TargetMode="External"/>'),
    "/ppt/slides/slide1.xml": (xml) => xml.replace(/(<p:cNvPr\b[^>]*name="Title 1"[^>]*?)\/>/u, '$1><a:hlinkClick xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdL"/></p:cNvPr>'),
    "/ppt/_rels/presentation.xml.rels": related('<Relationship Id="rIdA" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/commentAuthors" Target="commentAuthors.xml"/>'),
    "/ppt/commentAuthors.xml": '<p:cmAuthorLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cmAuthor id="0" name="Karl Wren" initials="KW" lastIdx="1" clrIdx="0"/></p:cmAuthorLst>',
  });
  expect(await of(file, "path")).toMatchObject([{ path: "file:///C:/Users/ann/fees.xlsx", as: "link", lines: [(await read(file, { slides: [1] }).then((r) => (r.ok ? r.lines[0]?.line : "")))] }]);
  expect((await of(file, "name")).filter((h) => h.as === "person")).toMatchObject([{ name: "Karl Wren" }]);
});
