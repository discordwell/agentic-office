// Footnotes and endnotes as a program makes the first and further ones, and reads and changes those of other programs.
import { DEFAULT_LIMITS, openPackage, replaceParts, savePackage } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { expect, test } from "vitest";
import { changed, compared, decided, named, refused, texts } from "../testing/calls.ts";
import { noteMark, para, partOf, run, table, word } from "../testing/word.ts";

const PLAIN = word(para(run("The quay is mended.")) + para(run("Boats pay by length, and boats pay by day.")) + table([["Berth", "Fee"]]));

test("the first note of a file stands after the words named, with its marks and links, and goes when it is rejected", async () => {
  const boats = await named(PLAIN, "Boats");
  const edits = [{ footnote: boats, on: "length", text: "In *metres*, see [the rules](https://example.org)." }];
  for (const tracked of [false, true]) {
    const r = await changed(PLAIN, edits, { tracked });
    expect(r.changes.map((c) => [c.kind, c.part, c.now, c.edit])).toEqual([
      ["text", "body", "Boats pay by length[^1], and boats pay by day.", 0],
      ["added", "footnotes", "[^1]: In *metres*, see <u>[the rules](https://example.org)</u>.", 0],
    ]);
    expect((await compared(PLAIN, r.file)).changes.map((c) => c.id)).toEqual(r.changes.map((c) => c.id));
    if (tracked) expect(await texts(await decided(r.file, "reject"))).toEqual(await texts(PLAIN));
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

test("a note whose text lacks Word's own mark is read and changed like the others", async () => {
  const file = word(para(run("One.") + noteMark(1)) + para(run("Two.") + noteMark(2)), { footnotes: { 1: "First words.", 2: "Second words." } });
  const bare = partOf(file, "/word/footnotes.xml").replace(/(<w:footnote w:id="2">.*?)<w:r><w:footnoteRef\/><\/w:r>/u, "$1");
  const open = openPackage(file, DEFAULT_LIMITS);
  const made = open.ok ? replaceParts(open.doc, [{ part: "/word/footnotes.xml" as PartName, text: bare }]) : open;
  if (!made.ok) throw new Error("the file does not open");
  const other = savePackage(made.doc);
  expect((await texts(other)).slice(2)).toEqual(["[^1]: First words.", "[^2]: Second words."]);
  const line = await named(other, "Second");
  for (const text of ["[^2]: Other words.", "Other words."]) expect((await texts((await changed(other, [{ line, text }])).file)).at(-1)).toBe("[^2]: Other words.");
});
