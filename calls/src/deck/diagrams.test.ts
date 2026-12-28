// The words in a SmartArt diagram: read under its box, each shape's at its level, and changed in the diagram's data and in
// the drawing of it that every viewer shows.
import { expect, test } from "vitest";
import type { DeckEdit } from "../index.ts";
import { diagrammed, partsOf, withPart } from "../testing/deck.ts";
import { changed, differing, lineWith, reading, refusal, said } from "../testing/edits.ts";

const [DATA, DRAWING] = ["/ppt/diagrams/data1.xml", "/ppt/diagrams/drawing1.xml"];
const wordsIn = (file: Uint8Array, part: string): string[] => [...(partsOf(file).get(part) ?? "").matchAll(/<a:t>([^<]*)/gu)].map((m) => m[1] ?? "");

test("a diagram's words are lines under its box, as deep as its tree has them", async () => {
  const { lines } = await reading(diagrammed());
  const box = lines.find((l) => l.text.startsWith("SmartArt diagram"));
  expect(lines.filter((l) => l.under === box?.line && l.kind === "paragraph").map((l) => [l.kind, l.text, l.words, l.shape])).toEqual([
    ["paragraph", "Spring", "Spring", 40],
    ["paragraph", "  Tar the hull", "Tar the hull", 40],
    ["paragraph", "Autumn", "Autumn", 40],
  ]);
});

test("other words go into the data and the drawing, in the look the drawing gives them, and nothing else changes", async () => {
  const file = diagrammed();
  const done = await changed(file, [{ line: (await lineWith(file, "Tar the hull")).line, words: "Tar the hull & deck\nMend sails" }, { line: (await lineWith(file, "Autumn")).line, text: "Winter" }]);
  // The words of a diagram are told together, on its box.
  expect(said(done)).toEqual([{ kind: "text", slide: 1, was: "Spring · Tar the hull · Autumn", now: "Spring · Tar the hull & deck · Mend sails · Winter", edit: 1 }]);
  expect(done.notes).toEqual([]);
  expect(differing(file, done.file)).toEqual([DATA, DRAWING]);
  for (const part of [DATA, DRAWING]) expect(wordsIn(done.file, part)).toEqual(["Spring", "Tar the hull &amp; deck", "Mend sails", "Winter"]);
  expect(partsOf(done.file).get(DRAWING)).toMatch(/sz="1600"\/><a:t>Mend sails.*sz="2400" b="1"\/><a:t>Winter/su);
});

test("a diagram's words change beside other edits, and what cannot be done with its shapes is refused", async () => {
  const file = diagrammed();
  const [head, spring, box] = [await lineWith(file, "What changes"), await lineWith(file, "Spring"), await lineWith(file, "SmartArt diagram")];
  const both = await changed(file, [{ line: head.line, words: "What stays" }, { line: spring.line, words: "March" }, { comment: spring.line, text: "Or April?" }]);
  expect(both.changes.map((c) => [c.kind, c.now, c.edit])).toEqual([["text", expect.stringContaining("What stays"), 0], ["text", "March · Tar the hull · Autumn", 1], ["comment", "Ann Teal: Or April?", 2]]);
  const codes = async (edits: readonly DeckEdit[]): Promise<unknown> => ((await refusal(file, edits)) as { code: string }[]).map((r) => r.code);
  for (const edit of [{ after: spring.line, text: "Summer" }, { remove: spring.line }]) expect(await codes([edit])).toEqual(["diagram_fixed"]);
  expect(await codes([{ line: spring.line, words: "March" }, { remove: box.line }])).toEqual(["line_removed"]);
  expect(await codes([{ line: spring.line, text: "**March**" }])).toEqual(["text_unread"]);
});

test("a diagram's lines are taken back as read gives them, and one that goes leaves none of its words in the file", async () => {
  const file = diagrammed();
  const two = await changed(file, [{ line: (await lineWith(file, "Tar the hull")).line, words: "Tar the hull\nMend\tsails" }]);
  const [box, tar] = [await lineWith(two.file, "SmartArt diagram"), await lineWith(two.file, "Tar the hull")];
  const same = await changed(two.file, [{ line: tar.line, text: tar.text }, { line: box.line, text: box.text }]);
  expect([same.file, same.changes]).toEqual([two.file, []]);
  const gone = await changed(file, [{ remove: (await lineWith(file, "SmartArt diagram")).line }]);
  expect([...partsOf(gone.file)].filter(([part, xml]) => part.includes("/diagrams/") || xml.includes("Tar the hull"))).toEqual([]);
});

test("a diagram whose drawing shows words that its data has not is left as it is", async () => {
  const file = withPart(diagrammed(), DATA, (xml) => xml.replaceAll(/<a:t>[^<]*<\/a:t>/gu, "<a:t></a:t>"));
  const shape = (await reading(file)).lines.find((l) => l.kind === "paragraph" && l.shape === 40);
  expect(await refusal(file, [{ line: shape?.line ?? "", words: "Winter" }])).toMatchObject([{ edit: 0, code: "diagram_fixed" }]);
});
