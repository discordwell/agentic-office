// A piece of a deck has one anchor: a slide, a shape, a bullet, a cell. It is the same at every open of the same file, on
// every machine, and through a save, a close and another program's save, which can number slides and shapes anew.
import { appendFileSync, readdirSync } from "node:fs";
import { join } from "node:path";
import { afterEach, beforeEach, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { anchoredLines, backOnThisMachine, changedOutside, onAnotherMachine } from "./testing/anchors.ts";
import { generatedDeck } from "./testing/decks.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { boxOf, contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";

beforeEach(onAnotherMachine);
afterEach(() => {
  removeCopies();
  backOnThisMachine();
});

/** Slides alike in their layout, one with bullets, boxes of like names and words. */
const deck = (): string =>
  written(
    "Kiln.pptx",
    smallDeck("Kiln", [
      { layout: "Title and Content", pieces: [titleOf("Two kilns, one yard"), contentOf(["Gas by day", "Wood by night", "Ash on Fridays"])] },
      { layout: "Title Only", pieces: [titleOf("What each firing costs"), boxOf("Note", 3, "See the ledger"), boxOf("Note", 4, "See the ledger")] },
      { layout: "Title and Content", pieces: [titleOf("Who tends the fire"), contentOf(["Gas by day", "Two people a night"])] },
    ]),
  );

const lines = (file: string): string[] => [
  ...readdirSync(join(`${file}.ao`, "slides")).sort(),
  ...anchoredLines(file).map((l) => `${l.anchor} ${l.rest}`),
];
const kept = (a: readonly string[], b: readonly string[]): string[] => a.filter((l) => b.includes(l));

it.each([
  ["a small deck", deck],
  ["a deck of tables, charts and groups", () => written("Brief.pptx", generatedDeck("briefing.6"))],
])("%s has the same anchors at every open and on every machine, no two alike", async (_, make) => {
  const file = make();
  await ao("open", file);
  const first = lines(file);
  await ao("close", file);
  await ao("open", file);
  const second = lines(file);
  onAnotherMachine();
  const copy = copied(file, "Copy.pptx");
  await ao("open", copy);
  expect(first.length).toBeGreaterThan(10);
  expect({ second, elsewhere: lines(copy) }).toEqual({ second: first, elsewhere: first });
  const all = anchoredLines(file).map((l) => l.anchor);
  expect(new Set(all).size).toBe(all.length);
});

it("keeps the anchor of every line a save left alone on a machine that saw none of it", async () => {
  const file = deck();
  await ao("open", file);
  const before = lines(file);
  edit(file, 2, /title/u, (l) => l.replace("each firing", "a firing"));
  const saved = await ao("save", file, "--close");
  expect(saved.exit, saved.text).toBe(0);
  onAnotherMachine();
  await ao("open", file);
  expect(kept(before, lines(file))).toHaveLength(before.length - 1);
});

it.each([
  ["while the folder is open", false],
  ["after a close", true],
])("keeps the anchor of each piece another program left alone, slides and shapes numbered anew %s", async (_, closed) => {
  const file = deck();
  await ao("open", file);
  appendFileSync(slidePath(file, 3), "text box · x 1.00 y 6.00 w 4.00 h 0.50: Gloves by the door\n");
  const saved = await ao("save", file);
  expect(saved.exit, saved.text).toBe(0);
  const before = lines(file);
  if (closed) await ao("close", file);
  changedOutside(file, (xml) =>
    xml.replace(/<p:sldId id="(\d+)"/gu, (_all, id: string) => `<p:sldId id="${515 - Number(id)}"`),
  );
  for (const n of [1, 2, 3])
    changedOutside(
      file,
      (xml) =>
        xml
          .replace(/<p:cNvPr id="(\d+)"/gu, (_all, id: string) => `<p:cNvPr id="${Number(id) + 1}"`)
          .replace("Wood by night", "Wood at dusk"),
      `/ppt/slides/slide${n}.xml`,
    );
  await ao("open", file);
  const now = lines(file);
  expect(now).toHaveLength(before.length);
  expect(kept(before, now)).toHaveLength(before.length - 1);
});
