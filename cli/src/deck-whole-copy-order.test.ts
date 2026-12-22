// A group's lines written a second time on its slide, beside a new text box and lines that stand put in another order:
// the copy, which the save makes whole, is drawn where its lines stand among them, back to front, as every new piece.
import { readFileSync, writeFileSync } from "node:fs";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const card = (name: string, x: number, text: string): GPiece => ({
  kind: "shape",
  name,
  geom: "roundRect",
  box: box(x, 4, 2.2, 1.2),
  fill: { rgb: "F2E6D9" },
  body: { paras: [{ runs: [{ text }] }] },
});
const PAIR: GPiece = { kind: "group", name: "Pair", box: box(1, 4, 5.2, 1.2), children: [card("Card 3", 1, "Bisque"), card("Card 4", 4, "Raku")] };

/** The first word of each of slide 1's pieces in the saved file, back to front: a group's, its first member's. */
const drawn = (file: string): string[] =>
  [...deckPart(file, "ppt/slides/slide1.xml").matchAll(/<p:(sp|grpSp)>.*?<\/p:\1>/gsu)].map((m) => /<a:t>(\w+)/u.exec(m[0])?.[1] ?? "");

type Row = "trug" | "pair" | "copy" | "slip";

/** Slide 1's lines under its title in the order given: a box and a group that stand, the group's copy, a new box. */
async function put(anchors: boolean, order: readonly Row[]): Promise<string> {
  const file = written("Kiln.pptx", smallDeck("Kiln", [{ layout: "Title Only", pieces: [titleOf("Kiln"), boxOf("TextBox 2", 2, "Trug"), PAIR] }]));
  await ao("open", file);
  const path = slidePath(file, 1);
  const lines = readFileSync(path, "utf8").split("\n");
  const at = (find: RegExp): number => lines.findIndex((l) => find.test(l));
  const [trug, pair] = [at(/: Trug$/u), at(/ group "Pair"/u)];
  const end = lines.findIndex((l, i) => i > pair && !l.startsWith("  "));
  const group = lines.slice(pair, end);
  const copy = group.map((l) => l.replace(/^(\{\w+\} group .* y )[\d.]+/u, "$15.60").replace("Bisque", "Saggar"));
  const blocks: Readonly<Record<Row, readonly string[]>> = {
    trug: [lines[trug] ?? ""],
    pair: group,
    copy: anchors ? copy : copy.map((l) => l.replace(/\{\w+\} ?/gu, "")),
    slip: ["text box · x 8.00 y 3.00 w 3.00 h 0.60: Slip"],
  };
  lines.splice(Math.min(trug, pair), end - Math.min(trug, pair), ...order.flatMap((k) => blocks[k]));
  writeFileSync(path, lines.join("\n"));
  const saved = await ao("save", file);
  expect(saved.exit, saved.text).toBe(0);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  return file;
}

const WORD: Readonly<Record<Row, string>> = { trug: "Trug", pair: "Bisque", copy: "Saggar", slip: "Slip" };
const orders: readonly (readonly Row[])[] = [
  ["trug", "pair", "slip", "copy"],
  ["trug", "slip", "pair", "copy"],
  ["trug", "slip", "copy", "pair"],
  ["trug", "pair", "copy", "slip"],
  ["copy", "slip", "trug", "pair"],
  ["pair", "slip", "copy", "trug"],
  ["pair", "copy", "trug"],
];

describe.each([
  ["with its anchors", true],
  ["without anchors", false],
] as const)("a group's copy %s is drawn where its lines stand", (_, anchors) => {
  it.each(orders.map((o) => [o.join(", "), o] as const))("%s", async (_name, order) => {
    expect(drawn(await put(anchors, order))).toEqual(["Kiln", ...order.map((k) => WORD[k])]);
  });
});
