// A slide deleted by its file, to which words of other slides lead: a copy of linked words shares the link with the
// words it is of, in another box, another cell or another slide, and the deletion takes the link off each of them, with
// their words as they were, and the receipt says where they stand.
import { rmSync, readFileSync, writeFileSync } from "node:fs";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const TO_FERNS = { link: { slide: 2 } };
const card = (name: string, y: number): GPiece => ({
  kind: "shape",
  name,
  geom: "roundRect",
  box: box(1, y, 4, 0.8),
  fill: { rgb: "F2E6D9" },
  body: { paras: [{ runs: [{ text: "Moss, then " }, { text: "the ferns", ...TO_FERNS }] }] },
});
const PIECES: Readonly<Record<string, GPiece>> = {
  "text box": boxOf("TextBox 2", 2, "On to the ferns", TO_FERNS),
  group: { kind: "group", name: "Mossy", box: box(1, 2, 4, 2), children: [card("Card 3", 2), card("Card 4", 3.2)] },
};

/** Three slides, the second with a piece whose words lead to the third, open. */
async function mosses(piece: GPiece): Promise<string> {
  const file = written(
    "Moss.pptx",
    smallDeck("Moss", [
      { layout: "Title Only", pieces: [titleOf("Walls")] },
      { layout: "Title Only", pieces: [titleOf("Mosses"), piece] },
      { layout: "Title Only", pieces: [titleOf("Ferns")] },
    ]),
  );
  expect((await ao("open", file)).exit).toBe(0);
  return file;
}

/** The lines of slide 2's piece, from its first to its last. */
function linesOf(file: string, kind: string): { readonly at: number; readonly lines: string[]; readonly block: string[] } {
  const lines = readFileSync(slidePath(file, 2), "utf8").trimEnd().split("\n");
  const at = lines.findIndex((l) => l.includes(`} ${kind}`));
  const end = lines.findIndex((l, i) => i > at && !l.startsWith("  "));
  return { at, lines, block: lines.slice(at, end < 0 ? lines.length : end) };
}
const lower = (l: string, i: number): string => (i === 0 ? l.replace(/ y [\d.]+/u, " y 5.00") : l);
const links = (file: string, n: number): number => deckPart(file, `/ppt/slides/slide${n}.xml`).split("hlinkClick").length - 1;
const words = (file: string, n: number): string => [...deckPart(file, `/ppt/slides/slide${n}.xml`).matchAll(/<a:t>([^<]*)/gu)].map((m) => m[1]).join("");

describe.each(Object.keys(PIECES))("a slide that a copied %s leads to", (kind) => {
  it.each([
    ["on the slide of the words it is of", 2],
    ["on another slide", 1],
  ])("is deleted, and the link taken off each: %s", async (_, n) => {
    const piece = PIECES[kind];
    if (piece === undefined) throw new Error(kind);
    const file = await mosses(piece);
    const { at, lines, block } = linesOf(file, kind);
    const copy = block.map(lower);
    if (n === 2) writeFileSync(slidePath(file, 2), `${lines.toSpliced(at + block.length, 0, ...copy).join("\n")}\n`);
    else writeFileSync(slidePath(file, n), `${readFileSync(slidePath(file, n), "utf8").trimEnd()}\n${copy.join("\n")}\n`);
    const c = await ao("save", file);
    expect(c.exit, c.text).toBe(0);
    const [was, linked] = [[1, 2].map((k) => words(file, k)), links(file, 1) + links(file, 2)];
    expect(linked).toBe(kind === "group" ? 4 : 2);
    rmSync(slidePath(file, 3));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect([links(file, 1), links(file, 2)]).toEqual([0, 0]);
    const [one, all] = kind === "group" ? [", in 2 places", ", in 4 places"] : ["", ", in 2 places"];
    const told = n === 2 ? [`- the link on slide 2 to slide 3${all}`] : [`- the link on slide 1 to slide 3${one}`, `- the link on slide 2 to slide 3${one}`];
    expect(s.text.split("\n").filter((l) => l.startsWith("- the link on"))).toEqual(told);
    expect([1, 2].map((k) => words(file, k))).toEqual(was);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });
});

describe("a line whose words lead to a slide the same save deletes", () => {
  const WALLS: GPiece = {
    kind: "shape",
    name: "TextBox 2",
    textBox: true,
    box: box(1, 2, 7, 1.6),
    body: { paras: [{ runs: [{ text: "Damp walls" }] }, { runs: [{ text: "Moss, then " }, { text: "the ferns", ...TO_FERNS }, { text: " in June" }] }, { runs: [{ text: "Dry walls" }] }] },
  };
  it.each([
    ["moved before another", (l: readonly string[]) => [l[1], l[0], l[2]], ["Moss, then the ferns in June", "Damp walls", "Dry walls"]],
    ["moved after another", (l: readonly string[]) => [l[0], l[2], l[1]], ["Damp walls", "Dry walls", "Moss, then the ferns in June"]],
    ["worded anew beside its link", (l: readonly string[]) => [l[0], l[1]?.replace("in June", "in July"), l[2]], ["Damp walls", "Moss, then the ferns in July", "Dry walls"]],
    ["worded anew in its link", (l: readonly string[]) => [l[0], l[1]?.replace("the ferns", "tall ferns"), l[2]], ["Damp walls", "Moss, then tall ferns in June", "Dry walls"]],
  ])("is written without the link, %s", async (_, change, paras) => {
    const file = await mosses(WALLS);
    const { at, lines, block } = linesOf(file, "text box");
    const own = block.filter((l) => /^ {2}(?:[•–] )?\{/u.test(l));
    expect(own).toHaveLength(3);
    expect(own[1]).toMatch(/\[the ferns\]\(slide3\.xml\)/u);
    const kept = block.filter((l) => !own.includes(l));
    writeFileSync(slidePath(file, 2), `${lines.toSpliced(at, block.length, ...kept, ...change(own).map((l) => l ?? "")).join("\n")}\n`);
    rmSync(slidePath(file, 3));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(s.text).toContain("- the link on slide 2 to slide 3");
    const now = [...deckPart(file, "/ppt/slides/slide2.xml").matchAll(/<a:p>.*?<\/a:p>/gsu)].map((m) => [...m[0].matchAll(/<a:t>([^<]*)/gu)].map((t) => t[1]).join(""));
    expect(now.slice(-3)).toEqual(paras);
    expect(links(file, 2)).toBe(0);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("is copied without the link, in the save that deletes the slide", async () => {
    const file = await mosses(WALLS);
    const { block } = linesOf(file, "text box");
    writeFileSync(slidePath(file, 1), `${readFileSync(slidePath(file, 1), "utf8").trimEnd()}\n${block.map(lower).join("\n")}\n`);
    rmSync(slidePath(file, 3));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect([words(file, 1).includes("Moss, then the ferns in June"), links(file, 1), links(file, 2)]).toEqual([true, 0, 0]);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });
});
