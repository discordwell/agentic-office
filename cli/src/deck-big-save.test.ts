// A save of a deck takes time with the number of its changes and never with their square: how often it reads the whole
// deck again does not grow with the pieces it moves, sizes and types over. Each read unpacks and binds every part, so
// a deck of forty slides with every box changed read once a box never ended.
import { readFileSync, writeFileSync } from "node:fs";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it, vi } from "vitest";
import type * as Package from "../../engine/service/src/core/opc/package.ts";
import { ao, reread, slidePath } from "./testing/deck-folder.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

const deck = { reads: 0 };

vi.mock("../../engine/service/src/core/opc/package.ts", async (original) => {
  const real = await original<typeof Package>();
  return {
    ...real,
    openPackage: (...args: Parameters<typeof real.openPackage>) => {
      deck.reads++;
      return real.openPackage(...args);
    },
  };
});

afterEach(removeCopies);

const SLIDES = 40;
const BOXES = 8;

/** A card of one line, the k-th of a slide's two rows of four. */
const card = (slide: number, k: number): GPiece => ({
  kind: "shape",
  name: `Card ${k + 1}`,
  geom: "rect",
  box: box(0.6 + 3 * (k % 4), 1.6 + 2.4 * Math.floor(k / 4), 2.6, 1.8),
  body: { paras: [{ runs: [{ text: `Loom ${slide} warp ${k + 1}`, size: 14 }] }] },
});

const mill = (): string =>
  written(
    "weaving mill.pptx",
    smallDeck(
      "Weaving mill",
      Array.from({ length: SLIDES }, (_, s) => ({
        layout: "Title Only" as const,
        pieces: [titleOf(`Loom ${s + 1}`), ...Array.from({ length: BOXES }, (_x, k) => card(s + 1, k))],
      })),
    ),
  );

/** Every card of the first `slides` slides moved, sized and typed over; how often the save then reads the deck. */
async function readsOfSave(file: string, slides: number): Promise<number> {
  expect((await ao("open", file)).exit).toBe(0);
  for (let n = 1; n <= slides; n++) {
    const path = slidePath(file, n);
    const to = readFileSync(path, "utf8")
      .replace(/ y (\d+\.\d+) w 2\.60 h 1\.80/gu, (_, y: string) => ` y ${(Number(y) + 0.1).toFixed(2)} w 2.50 h 1.60`)
      .replace(/\bLoom (\d+) warp (\d)/gu, "Telar $1 urdimbre $2");
    writeFileSync(path, to);
  }
  const before = deck.reads;
  const saved = await ao("save", file);
  expect(saved.exit).toBe(0);
  return deck.reads - before;
}

it("reads the deck no more often for every box of forty slides than for those of one", { timeout: 300_000 }, async () => {
  const file = mill();
  const one = await readsOfSave(copied(file, "one slide.pptx"), 1);
  const all = await readsOfSave(file, SLIDES);
  const last = await reread(file, SLIDES);
  expect(last.match(/w 2\.50 h 1\.60\b.*Telar 40 urdimbre \d/gu)).toHaveLength(BOXES);
  // A call holds 300 changes at most, so 320 pieces typed over and placed take two calls each where one slide's take one.
  expect(all - one).toBeLessThanOrEqual(2);
});
