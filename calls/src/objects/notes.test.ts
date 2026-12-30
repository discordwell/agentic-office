// Footnotes and endnotes as a program makes the first and further ones.
import { DEFAULT_LIMITS, openPackage, replaceParts, savePackage } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { expect, test } from "vitest";
import { changed, compared, decided, named, refused, texts } from "../testing/calls.ts";
import { noteMark, para, partOf, run, table, tracked, word } from "../testing/word.ts";

const PLAIN = word(para(run("The quay is mended.")) + para(run("Boats pay by length, and boats pay by day.")) + table([["Berth", "Fee"]]));

test("the first note of a file stands after the words named, with its marks and links, and goes when it is rejected", async () => {
  const boats = await named(PLAIN, "Boats");
  const edits = [{ footnote: boats, on: "length", text: "In *metres*, see [the rules](https://example.org)." }];
  for (const on of [false, true]) {
    const r = await changed(PLAIN, edits, { tracked: on });
    expect(r.changes.map((c) => [c.kind, c.part, c.now, c.edit])).toEqual([
      ["text", "body", "Boats pay by length[^1], and boats pay by day.", 0],
      ["added", "footnotes", "[^1]: In *metres*, see <u>[the rules](https://example.org)</u>.", 0],
    ]);
    expect((await compared(PLAIN, r.file)).changes.map((c) => c.id)).toEqual(r.changes.map((c) => c.id));
    if (on) expect(await texts(await decided(r.file, "reject"))).toEqual(await texts(PLAIN));
  }
});

test("a note before another counts first, in a cell too, and an endnote has its own numbers and paragraphs", async () => {
  const first = (await changed(PLAIN, [{ footnote: await named(PLAIN, "Berth"), on: "Fee", text: "In euros." }])).file;
  const quay = await named(first, "quay");
  const r = await changed(first, [
    { line: quay, text: "The quay is mended again." },
    { footnote: quay, on: "again", text: "In May." },
    { endnote: quay, text: "By hand.\nOr by crane." },
  ]);
  expect(await texts(r.file)).toEqual([
    "The quay is mended again[^1].[^e1]",
    "Boats pay by length, and boats pay by day.",
    expect.stringContaining("⟦table"),
    "| Berth | Fee[^2] |",
    "[^1]: In May.",
    "[^2]: In euros.",
    "[^e1]: By hand.",
    "[^e1] Or by crane.",
  ]);
  expect(r.changes.filter((c) => c.followed)).toEqual([]);
  expect(r.changes[0]).toMatchObject({ edit: 0, edits: [0, 1, 2] });
});

test("a refusal says how a new note is written, and which of several words is meant", async () => {
  const boats = await named(PLAIN, "Boats");
  const one = async (edit: object): Promise<unknown[]> => (await refused(PLAIN, [edit as never])).refused.map((r) => [r.code, r.said]);
  expect(await one({ line: boats, text: "Boats pay[^1] by length." })).toEqual([["read_only_changed", expect.stringContaining("{ footnote: line, text, on }")]]);
  expect(await one({ footnote: boats, on: "pay", text: "x" })).toEqual([["words_ambiguous", expect.stringContaining("`nth`")]]);
  expect(await one({ footnote: boats, text: "[centered] x" })).toEqual([["not_words", expect.any(String)]]);
});

/** `file` with the text of its footnotes otherwise. */
function withNotes(file: Uint8Array, to: (xml: string) => string): Uint8Array {
  const open = openPackage(file, DEFAULT_LIMITS);
  const made = open.ok ? replaceParts(open.doc, [{ part: "/word/footnotes.xml" as PartName, text: to(partOf(file, "/word/footnotes.xml")) }]) : open;
  if (!made.ok) throw new Error("the file does not open");
  return savePackage(made.doc);
}
const TWO = word(para(run("One") + noteMark(1) + run(".")) + para(run("Two") + noteMark(2) + run(".")), { footnotes: { 1: "First words.", 2: "Second words." } });

test("a tracked new note is one change, and its author takes it out again whole", async () => {
  const boats = await named(PLAIN, "Boats");
  const r = await changed(PLAIN, [{ footnote: boats, on: "length", text: "In metres.\nOr feet." }], { tracked: true });
  const [id] = r.changes.map((c) => c.pending);
  expect(r.changes.map((c) => c.pending)).toEqual([id, id, id]);
  expect(await texts((await changed(r.file, [{ reject: id ?? "" }])).file)).toEqual(await texts(PLAIN));
  for (const on of [false, true])
    for (const edit of [{ remove: await named(r.file, "In metres") }, { line: await named(r.file, "Boats"), text: "Boats pay by length, and boats pay by day." }]) {
      const back = (await changed(r.file, [edit], { tracked: on })).file;
      expect(await texts(back)).toEqual(await texts(PLAIN));
      expect(partOf(back, "/word/footnotes.xml")).not.toContain("metres");
    }
});

test("a new note looks as the file's own notes do, in the quotes of the document", async () => {
  const look = '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="16"/></w:rPr>';
  const file = withNotes(word(para(run("The “big” boat’s fee") + noteMark(1) + run(" is due.")), { footnotes: { 1: "First words." } }), (xml) =>
    xml.replace(/<w:footnote w:id="1">.*?<\/w:footnote>/u, `<w:footnote w:id="1"><w:p><w:pPr><w:ind w:left="284" w:hanging="284"/></w:pPr><w:r><w:footnoteRef/></w:r><w:r>${look}<w:tab/><w:t>First words.</w:t></w:r></w:p></w:footnote>`));
  const made = (await changed(file, [{ footnote: await named(file, "boat"), text: `It's "small".` }])).file;
  expect((await texts(made)).at(-1)).toContain("[^2]:⇥It’s “small”.");
  expect(partOf(made, "/word/footnotes.xml")).toContain(`<w:pPr><w:ind w:left="284" w:hanging="284"/></w:pPr><w:r><w:footnoteRef/></w:r><w:r>${look}<w:tab/><w:t xml:space="preserve">It’s`);
});

test("notes after the same words stand in the order of the edits, after one that is there", async () => {
  const one = await named(TWO, "One");
  const r = await changed(TWO, [{ footnote: one, on: "One", text: "Then this." }, { footnote: one, on: "One", text: "Then that." }]);
  expect(await texts(r.file)).toEqual(["One[^1][^2][^3].", "Two[^4].", "[^1]: First words.", "[^2]: Then this.", "[^3]: Then that.", "[^4]: Second words."]);
});

test("a note stands inside words that somebody else has pending, which stay theirs", async () => {
  const file = word(para(run("Boats pay ") + tracked("ins", 7, "by length.")));
  const r = await changed(file, [{ footnote: await named(file, "Boats"), on: "by", text: "In metres." }], { tracked: true });
  const [mine] = r.changes.map((c) => c.pending);
  const without = await changed(r.file, [{ reject: mine ?? "" }]);
  expect(await texts(without.file)).toEqual(["Boats pay by length."]);
  expect(await texts(await decided(without.file, "reject"))).toEqual(["Boats pay "]);
});

