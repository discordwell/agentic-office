// A new piece typed whole on a slide that stands, headed by an anchor made up for it as the lines beside it have theirs,
// is that new piece, and the made-up anchor its name for the arrows the same save makes, on a new slide too. An anchor
// a sign or two off one of the slide's that is on no line now is that one mistyped, and is read as it. A line moved in
// the file is one entry of the receipt, whatever stands below it.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { anchorAt, chartOpened, connectorsIn, joined, lineIn, step } from "./testing/flow-chart.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

const two = (): Promise<string> =>
  chartOpened([
    step("card the wool", 1, 2),
    step("wet the felt", 4, 2),
    step("dry it flat", 4, 4),
    joined("card the wool", "wet the felt", [2.6, 2.4, 1.4, 0]),
  ]);
const at = (file: string, words: string): string => anchorAt(file, new RegExp(`: ${words}$`, "u"));

it("makes a box and its arrow typed under made-up anchors in one save, the arrow led to the box by that name", async () => {
  const file = await two();
  const b = at(file, "wet the felt");
  pieceAdded(
    file,
    1,
    [
      "{n1b2ra} rounded rectangle · x 7.00 y 2.00 w 1.60 h 0.80",
      "  **roll the mat**",
      "  twice over",
      `{q5t8ny} arrow from ${b} right to {n1b2ra} left · x 5.60 y 2.40 w 1.40 h 0.00`,
    ].join("\n"),
  );
  const { exit, text } = await ao("save", file);
  expect(text).not.toMatch(/not written/iu);
  expect(text).toContain(`an arrow added from ${b} to "roll the mat"`);
  expect(text).toMatch(/: \{n1b2ra\} and \{q5t8ny\} are no anchors of this deck: read as the names of new pieces, which get anchors of their own$/mu);
  expect(exit).toBe(0);
  const box = /^(\{\w+\}) rounded rectangle · x 7\.00 [^\n]*\n {2}\{\w+\} \*\*roll the mat\*\*\n {2}\{\w+\} twice over$/mu.exec(await reread(file, 1));
  expect(box?.[1]).toBeDefined();
  expect(await lineIn(file, / x 5\.60 /u)).toContain(`arrow from ${b} right to ${box?.[1] ?? ""} left · x 5.60 y 2.40 w 1.40 h 0.00`);
  expect(connectorsIn(file)).toHaveLength(2);
});

it("makes the arrow where its line has no anchor and the box's lines each have one made up", async () => {
  const file = await two();
  const b = at(file, "wet the felt");
  const box = "{n1b2ra} rounded rectangle · x 7.00 y 2.00 w 1.60 h 0.80";
  pieceAdded(file, 1, [box, "  {k3w9da} **roll the mat**", "  {k3w9db} twice over", `arrow from ${b} right to {n1b2ra} left`].join("\n"));
  const { exit, text } = await ao("save", file);
  expect(text).not.toMatch(/not written/iu);
  expect(exit).toBe(0);
  const made = /^(\{\w+\}) rounded rectangle · x 7\.00 [^\n]*\n {2}\{\w+\} \*\*roll the mat\*\*\n {2}\{\w+\} twice over$/mu.exec(await reread(file, 1));
  expect(await lineIn(file, / x 5\.60 /u)).toContain(`arrow from ${b} right to ${made?.[1] ?? "no box"} left`);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});

it("reads an anchor mistyped by a sign as the slide's own that is on no line", async () => {
  const file = await two();
  const own = at(file, "dry it flat");
  const off = own.replace(/.\}$/u, (s) => (s === "q}" ? "r}" : "q}"));
  edit(file, 1, /: dry it flat$/u, (l) => l.replace(own, off).replace("x 4.00", "x 7.00"));
  const { exit, text } = await ao("save", file);
  expect(text).toContain(`${own} moved to x 7.00 y 4.00`);
  expect(text).toContain(`${off} is no anchor of this deck: read as ${own}, which is on no other line`);
  expect(text).not.toMatch(/deleted|rectangle added|not written/iu);
  expect(exit).toBe(0);
  expect(at(file, "dry it flat")).toBe(own);
});

it("leads a new slide's arrows by the names made up for its boxes", async () => {
  const file = await two();
  writeFileSync(
    join(`${file}.ao`, "slides", "02-mats.md"),
    [
      '# slide · layout "Title Only"',
      "title: Mats",
      "{bx0001} rounded rectangle · x 1.00 y 2.00 w 2.00 h 1.00: cut the mat",
      "{bx0002} rounded rectangle · x 5.00 y 2.00 w 2.00 h 1.00: sew the hem",
      "{ar0001} arrow from {bx0001} right to {bx0002} left",
      "",
    ].join("\n"),
  );
  const { exit, text } = await ao("save", file);
  expect(text).not.toMatch(/not written/iu);
  expect(exit).toBe(0);
  const slide = deckPart(file, "/ppt/slides/slide2.xml");
  const idOf = (words: string): string | undefined =>
    slide.split("<p:sp>").find((s) => s.includes(words))?.match(/<p:cNvPr id="(\d+)"/u)?.[1];
  expect(slide).toContain(`<a:stCxn id="${idOf("cut the mat") ?? ""}" idx="3"/><a:endCxn id="${idOf("sew the hem") ?? ""}" idx="1"/>`);
});

it("tells a line moved in the file as one entry", async () => {
  const file = await two();
  const [wool, flat] = [at(file, "card the wool"), at(file, "dry it flat")];
  const path = slidePath(file, 1);
  const lines = readFileSync(path, "utf8").split("\n");
  const moved = lines.find((l) => l.startsWith(flat)) ?? "";
  writeFileSync(path, lines.flatMap((l) => (l === moved ? [] : l.startsWith(wool) ? [l, moved] : [l])).join("\n"));
  const { text } = await ao("save", file);
  expect(text).toContain("1 change written");
  expect(text).toContain(`: ${flat} now read after ${wool}`);
  expect(text.match(/now read/gu)).toHaveLength(1);
  const order = [...deckPart(file, "/ppt/slides/slide1.xml").matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((m) => m[1]);
  expect(order).toEqual(["Felt steps", "card the wool", "dry it flat", "wet the felt"]);
});
