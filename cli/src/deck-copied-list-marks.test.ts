// A group, a text box or a card copied whole by its lines keeps the list mark of every paragraph: a number stays a number
// of its list, a bullet a bullet, and a paragraph without one has none, where the lines ask nothing else.
import { readFileSync, writeFileSync } from "node:fs";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { withPart } from "./testing/book-part.ts";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const list: GPiece = {
  kind: "shape",
  name: "Card 5",
  geom: "rect",
  box: box(1, 2, 4, 1.6),
  fill: { rgb: "F2E6D9" },
  body: {
    paras: [
      { runs: [{ text: "Dig the bed" }], bullet: { char: "•" } },
      { runs: [{ text: "Rake it level" }], bullet: { char: "#" } },
      { runs: [{ text: "Sow the leeks" }] },
    ],
  },
};
const plate: GPiece = { kind: "shape", name: "Plate 6", geom: "rect", box: box(5.4, 2, 1, 1.6), fill: { rgb: "D9E8F5" } };
const GROUP: GPiece = { kind: "group", name: "Group 4", box: box(1, 2, 5.4, 1.6), children: [list, plate] };

/** Each paragraph's words of slide 1, with its list mark. */
const marks = (file: string): string[] =>
  [...deckPart(file, "ppt/slides/slide1.xml").matchAll(/<a:p>.*?<\/a:p>/gsu)].map((m) => {
    const mark = m[0].includes("<a:buAutoNum") ? "1. " : m[0].includes("<a:buChar") ? "• " : "";
    return mark + (/<a:t>([^<]*)/u.exec(m[0])?.[1] ?? "");
  });

it.each([
  ["a group copied with its lines", GROUP, /\} group/u, false],
  ["a card copied with its lines", list, /\} rectangle/u, false],
  ["a group's lines typed again without their anchors", GROUP, /\} group/u, true],
])("%s", async (_, piece, head, bare) => {
  const plain = smallDeck("Leeks", [{ layout: "Title Only", pieces: [titleOf("Leek rows"), piece] }]);
  const numbered = withPart(plain, "ppt/slides/slide1.xml", '<a:buChar char="#"/>', '<a:buAutoNum type="arabicPeriod"/>');
  const file = written("Leeks.pptx", numbered);
  expect(marks(file)).toEqual(["Leek rows", "• Dig the bed", "1. Rake it level", "Sow the leeks"]);

  await ao("open", file);
  const path = slidePath(file, 1);
  const text = readFileSync(path, "utf8");
  const lines = text.split("\n");
  const at = lines.findIndex((l) => head.test(l));
  const end = lines.findIndex((l) => l.startsWith("notes"));
  const copy = lines.slice(at, end).map((l, i) => (i === 0 ? l.replace(/y [\d.]+/u, "y 4.50") : l).replace(bare ? /\{\w+\} /gu : "", ""));
  writeFileSync(path, [...lines.slice(0, end), ...copy, ...lines.slice(end)].join("\n"));
  const saved = await ao("save", file);
  expect(saved.exit, saved.text).toBe(0);
  const mine = ["• Dig the bed", "1. Rake it level", "Sow the leeks"];
  expect(marks(file), saved.text).toEqual(["Leek rows", ...mine, ...mine]);
});

it("a line of a numbered list copied with its anchor is the next of its list", async () => {
  const plain = smallDeck("Leeks", [{ layout: "Title Only", pieces: [titleOf("Leek rows"), list] }]);
  const numbered = withPart(plain, "ppt/slides/slide1.xml", '<a:buChar char="#"/>', '<a:buAutoNum type="arabicPeriod"/>');
  const file = written("Leeks.pptx", numbered);
  await ao("open", file);
  const path = slidePath(file, 1);
  writeFileSync(path, readFileSync(path, "utf8").replace(/^( *\{\w+\} 1\. )Rake it level$/mu, "$&\n$1Water it"));
  const saved = await ao("save", file);
  expect(saved.exit, saved.text).toBe(0);
  expect(marks(file), saved.text).toEqual(["Leek rows", "• Dig the bed", "1. Rake it level", "1. Water it", "Sow the leeks"]);
  expect(readFileSync(slidePath(file, 1), "utf8")).toMatch(/\} 2\. Water it$/mu);
});
