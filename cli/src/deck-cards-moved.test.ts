// The lines of a card moved among those of its row: the card goes to that place in the row, and the others make room,
// so the slide shows the cards in the order of their lines. Boxes typed anew stand as typed, and lines put in the order
// the cards stand in already move none of them.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

/** A deck whose slide 2 holds three cards in a row with arrows between them, or cards of other headings as `how` has them. */
async function steps(headings: readonly string[] = ["Sow", "Weed", "Lift"], how = "row · join arrow · x 0.60 y 1.85 w 12.00 h 1.80"): Promise<string> {
  const file = written("Steps.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const cards = headings.flatMap((h) => [`  - heading: ${h}`, "    text: By hand"]);
  const lines = ['# slide · layout "Title Only"', "title: Three steps", `pieces · ${how}`, ...cards];
  writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${lines.join("\n")}\n`);
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  return file;
}

/** The lines of each card, put back as `change` leaves them; then a save. */
async function arranged(file: string, change: (cards: readonly string[]) => readonly string[]) {
  const path = slidePath(file, 2);
  const card = / {2}\{\w+\} rounded rectangle.*\n(?: {4}.*\n)+/gu;
  const text = readFileSync(path, "utf8");
  const now = change(text.match(card) ?? []);
  let k = 0;
  writeFileSync(path, text.replace(card, () => now[k++] ?? ""));
  return ao("save", file);
}

/** The cards as the file draws them: each one's heading and its left side in inches, in the order they are read. */
const cards = (file: string): (readonly [string, number])[] =>
  [...deckPart(file, "/ppt/slides/slide2.xml").matchAll(/<p:sp>.*?<\/p:sp>/gsu)]
    .map((m) => [/<a:t>([^<]*)/u.exec(m[0])?.[1] ?? "", Number(/<a:off x="(\d+)"/u.exec(m[0])?.[1] ?? 0) / 914_400] as const)
    .filter(([words]) => /^(?:Sow|Weed|Lift)$/u.test(words))
    .map(([words, x]) => [words, Math.round(x * 100) / 100] as const);
const PLACES = [0.6, 4.82, 9.04];
const atPlaces = (...headings: readonly string[]): (readonly [string, number])[] => headings.map((h, i) => [h, PLACES[i] ?? 0] as const);

describe("a card's lines moved among its row's", () => {
  it.each([
    ["the second before the first", [1, 0, 2], ["Weed", "Sow", "Lift"]],
    ["the last before all", [2, 0, 1], ["Lift", "Sow", "Weed"]],
    ["the first after all", [1, 2, 0], ["Weed", "Lift", "Sow"]],
  ])("put the card there, %s", async (_, order, headings) => {
    const file = await steps();
    expect(cards(file)).toEqual(atPlaces("Sow", "Weed", "Lift"));
    const s = await arranged(file, (lines) => order.map((k) => lines[k] ?? ""));
    expect(s.exit, s.text).toBe(0);
    expect(s.text).toMatch(/^Saved Steps\.pptx/u);
    expect(cards(file)).toEqual(atPlaces(...headings));
    expect([...readFileSync(slidePath(file, 2), "utf8").matchAll(/\*\*(\w+)\*\*/gu)].map((m) => m[1])).toEqual(headings);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("put the card there in a grid, each after it a place on, into the next row too", async () => {
    const file = await steps(["Ash", "Birch", "Cedar", "Elm", "Fir", "Hazel"], "grid 3 · x 0.60 y 1.85 w 12.00 h 4.40");
    const boxes = (): string[] => [...readFileSync(slidePath(file, 2), "utf8").matchAll(/^ {2}\{\w+\} rounded rectangle · (x \S+ y \S+)/gmu)].map((m) => m[1] ?? "");
    const were = boxes();
    const s = await arranged(file, ([a = "", b = "", c = "", d = "", e = "", f = ""]) => [a, e, b, c, d, f]);
    expect(s.exit, s.text).toBe(0);
    const text = readFileSync(slidePath(file, 2), "utf8");
    expect([...text.matchAll(/\*\*(\w+)\*\*/gu)].map((m) => m[1])).toEqual(["Ash", "Fir", "Birch", "Cedar", "Elm", "Hazel"]);
    expect(were).toHaveLength(6);
    expect(boxes()).toEqual(were);
  });

  it("closes no gap a deleted card leaves", async () => {
    const file = await steps();
    const s = await arranged(file, ([, weed = "", lift = ""]) => [lift, weed]);
    expect(s.exit, s.text).toBe(0);
    expect(cards(file)).toEqual([["Lift", 4.82], ["Weed", 9.04]]);
  });

  it("leave the boxes typed with them as typed", async () => {
    const file = await steps();
    const s = await arranged(file, ([sow = "", weed = "", lift = ""]) => [weed.replace("x 4.82", "x 0.60"), sow.replace("x 0.60", "x 4.82"), lift]);
    expect(s.exit, s.text).toBe(0);
    expect(cards(file)).toEqual(atPlaces("Weed", "Sow", "Lift"));
  });

  it("move no card where they come to stand in the order of the places", async () => {
    const file = await steps();
    await arranged(file, ([sow = "", weed = "", lift = ""]) => [sow.replace("x 0.60", "x 4.82"), weed.replace("x 4.82", "x 0.60"), lift]);
    expect(cards(file)).toEqual([["Sow", 4.82], ["Weed", 0.6], ["Lift", 9.04]]);
    const s = await arranged(file, ([sow = "", weed = "", lift = ""]) => [weed, sow, lift]);
    expect(s.exit, s.text).toBe(0);
    expect(cards(file)).toEqual(atPlaces("Weed", "Sow", "Lift"));
  });
});

describe("a card copied, box and all, in the save that deletes another of its row", () => {
  it("goes in where its lines stand", async () => {
    const file = await steps();
    const s = await arranged(file, ([sow = "", , lift = ""]) => [sow, "", lift + lift.replace("**Lift**", "**Store**").replace("By hand", "In sand")]);
    expect(s.exit, s.text).toBe(0);
    expect([...readFileSync(slidePath(file, 2), "utf8").matchAll(/\*\*(\w+)\*\*/gu)].map((m) => m[1])).toEqual(["Sow", "Lift", "Store"]);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });
});

describe("a card typed before the first of its row", () => {
  it("is refused so where others of the row change places too", async () => {
    const file = await steps();
    const s = await arranged(file, ([sow = "", weed = "", lift = ""]) => ["  - heading: Sieve\n    text: Mesh\n" + weed, sow, lift]);
    expect(s.exit, s.text).toBe(1);
    expect(s.text).toMatch(/no card stands above this one: write it under the lines of \{\w+\}, save/u);
    expect(cards(file)).toEqual(atPlaces("Weed", "Sow", "Lift"));
  });


  it("is refused with the two saves that put it there, and they do", async () => {
    const file = await steps();
    const typed = "  - heading: Sieve\n    text: Fine mesh\n";
    const s = await arranged(file, ([sow = "", ...rest]) => [typed + sow, ...rest]);
    expect(s.exit, s.text).toBe(1);
    expect(s.text).toMatch(/no card stands above this one: write it under the lines of \{\w+\}, save, then move its lines before that card's and save again/u);
    const path = slidePath(file, 2);
    expect(readFileSync(path, "utf8")).toMatch(/^\{\w+\} group .*\n(?: {2}alt: .*\n)? {2}- heading: Sieve\n {4}text: Fine mesh\n {2}\{\w+\} rounded rectangle .*\n {4}\{\w+\} \*\*Sow\*\*/mu);
    const again = await ao("save", file);
    expect(again.exit, again.text).toBe(1);
    expect(cards(file)).toEqual(atPlaces("Sow", "Weed", "Lift"));
    writeFileSync(path, readFileSync(path, "utf8").replace(typed, ""));
    expect((await arranged(file, ([sow = "", ...rest]) => [sow + typed, ...rest])).exit).toBe(0);
    const moved = await arranged(file, ([sow = "", sieve = "", ...rest]) => [sieve, sow, ...rest]);
    expect(moved.exit, moved.text).toBe(0);
    expect([...readFileSync(path, "utf8").matchAll(/\*\*(\w+)\*\*/gu)].map((m) => m[1])).toEqual(["Sieve", "Sow", "Weed", "Lift"]);
    expect(cards(file)[0]?.[0]).toBe("Sow");
  });
});

describe("a card typed anew in the save that moves others of its row", () => {
  it.each([
    ["after the one that moves", (typed: string, [sow = "", weed = "", lift = ""]: readonly string[]) => [weed, sow + typed, lift], ["Weed", "Sow", "Sieve", "Lift"]],
    ["after the one that stood last", (typed: string, [sow = "", weed = "", lift = ""]: readonly string[]) => [sow, lift + typed, weed], ["Sow", "Lift", "Sieve", "Weed"]],
    ["after one that makes room", (typed: string, [sow = "", weed = "", lift = ""]: readonly string[]) => [lift, sow, weed + typed], ["Lift", "Sow", "Weed", "Sieve"]],
  ])("goes in where its lines stand, %s", async (_, change, headings) => {
    const file = await steps(["Sow", "Weed", "Lift"], "row · x 0.60 y 1.85 w 12.00 h 1.80");
    const s = await arranged(file, (lines) => change("  - heading: Sieve\n    text: Mesh\n", lines));
    expect(s.exit, s.text).toBe(0);
    const text = readFileSync(slidePath(file, 2), "utf8");
    expect([...text.matchAll(/\*\*(\w+)\*\*/gu)].map((m) => m[1])).toEqual(headings);
    const lefts = [...text.matchAll(/^ {2}\{\w+\} rounded rectangle · x (\S+)/gmu)].map((m) => Number(m[1]));
    expect(lefts).toEqual([...lefts].sort((a, b) => a - b));
    expect(lefts).toHaveLength(4);
    for (const [, card = "", x = ""] of s.text.matchAll(/\{(\w+)\} moved to x (\S+)/gu)) expect(text).toContain(`{${card}} rounded rectangle · x ${x} `);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });
});
