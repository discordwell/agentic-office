// A save of a deck takes time with the number of its changes and never with their square: how often it writes the deck
// and reads it back does not grow with the slides it changes, whatever it changes on each, and a read after a write
// parses what the write changed and no other part. A deck of forty slides with every box changed, written and read
// whole once a box, never ended.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it, vi } from "vitest";
import type * as Package from "../../engine/service/src/core/opc/package.ts";
import type * as Anchor from "../../engine/types/src/anchor.ts";
import type * as Twins from "../../engine/service/src/core/pieces/twins.ts";
import type * as Chain from "../../engine/service/src/core/pml/inherit-chain.ts";
import type * as Tokenize from "../../engine/service/src/core/xml/tokenize.ts";
import { ao, reread, slidePath } from "./testing/deck-folder.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

const deck = { reads: 0, parts: 0, sought: 0, views: 0, looks: 0 };

vi.mock("../../engine/service/src/core/pml/inherit-chain.ts", async (original) => {
  const real = await original<typeof Chain>();
  return {
    ...real,
    tailOf: (...args: Parameters<typeof real.tailOf>) => {
      deck.looks++;
      return real.tailOf(...args);
    },
  };
});

vi.mock("../../engine/types/src/anchor.ts", async (original) => {
  const real = await original<typeof Anchor>();
  return {
    ...real,
    nearestIssued: (...args: Parameters<typeof real.nearestIssued>) => {
      deck.sought++;
      return real.nearestIssued(...args);
    },
  };
});

vi.mock("../../engine/service/src/core/pieces/twins.ts", async (original) => {
  const real = await original<typeof Twins>();
  return {
    ...real,
    notesTwins: (...args: Parameters<typeof real.notesTwins>) => {
      deck.views++;
      return real.notesTwins(...args);
    },
  };
});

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

vi.mock("../../engine/service/src/core/xml/tokenize.ts", async (original) => {
  const real = await original<typeof Tokenize>();
  return {
    ...real,
    tokenizeXml: (...args: Parameters<typeof real.tokenizeXml>) => {
      deck.parts++;
      return real.tokenizeXml(...args);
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

type Edit = (slide: string, n: number) => string;

/** The first `slides` slides' files through `edit`, saved; how often the save read the deck, and how many parts in all. */
async function readsOf(file: string, slides: number, edit: Edit): Promise<{ readonly reads: number; readonly parts: number }> {
  expect((await ao("open", file)).exit).toBe(0);
  for (let n = 1; n <= slides; n++) {
    const path = slidePath(file, n);
    writeFileSync(path, edit(readFileSync(path, "utf8"), n));
  }
  const before = { ...deck };
  const saved = await ao("save", file);
  expect(saved.text).not.toContain("Not written");
  expect(saved.exit).toBe(0);
  return { reads: deck.reads - before.reads, parts: deck.parts - before.parts };
}

/** How many reads the save of `edit` on every slide takes more than that of `edit` on one, and the last slide after. */
async function more(edit: Edit): Promise<{ readonly reads: number; readonly last: string }> {
  const file = mill();
  const one = await readsOf(copied(file, "one slide.pptx"), 1, edit);
  const all = await readsOf(file, SLIDES, edit);
  return { reads: all.reads - one.reads, last: await reread(file, SLIDES) };
}

/** Lines of new pieces, put before the slide's notes. */
const added = (slide: string, lines: readonly string[]): string =>
  slide.replace(/^notes \{/mu, `${lines.join("\n")}\nnotes {`);

it("reads the deck no more often for every box of forty slides than for those of one", { timeout: 300_000 }, async () => {
  const { reads, last } = await more((slide) =>
    slide
      .replace(/ y (\d+\.\d+) w 2\.60 h 1\.80/gu, (_, y: string) => ` y ${(Number(y) + 0.1).toFixed(2)} w 2.50 h 1.60`)
      .replace(/\bLoom (\d+) warp (\d)/gu, "Telar $1 urdimbre $2"),
  );
  expect(last.match(/w 2\.50 h 1\.60\b.*Telar 40 urdimbre \d/gu)).toHaveLength(BOXES);
  // A call holds 300 changes at most, so 320 pieces typed over and placed take two calls each where one slide's take one.
  expect(reads).toBeLessThanOrEqual(2);
});

it("reads the deck no more often for new pieces on forty slides than for those of one", { timeout: 300_000 }, async () => {
  const sought = deck.sought;
  const { reads, last } = await more((slide, n) =>
    added(slide, [
      `text box · x 0.60 y 6.40 w 3.00 h 0.40: Weft count ${n}`,
      `text box · x 4.60 y 6.40 w 3.00 h 0.40: Pick rate ${n}`,
      `rectangle · x 9.60 y 6.30 w 2.60 h 0.60: Selvedge ${n}`,
      "table · x 0.60 y 0.20 w 4.00 h 0.80",
      "  | Reed | Picks |",
      `  | ${n} | ${n + 7} |`,
    ]),
  );
  for (const words of ["Weft count 40", "Pick rate 40", "Selvedge 40", "Reed"]) expect(last).toContain(words);
  expect(reads).toBeLessThanOrEqual(2);
  // Each unit it makes is new to the deck before it, which is no reason to look for the anchors most like its own.
  expect(deck.sought).toBe(sought);
});

it("reads the deck no more often for forty slides' new lines in a list than for one's", { timeout: 300_000 }, async () => {
  const { reads, last } = await more((slide, n) =>
    slide.replace(/^(\{\w+\} rectangle .*): (Loom \d+ warp 1)$/mu, (_, head: string, words: string) => `${head}:\n  ${words}\n  Sley ${n}`),
  );
  expect(last).toContain("Sley 40");
  expect(reads).toBeLessThanOrEqual(2);
});

it("reads the deck no more often for forty copies of a slide than for one, and looks through the new slides alone", { timeout: 300_000 }, async () => {
  const copies = async (file: string, count: number): Promise<{ reads: number; looks: number }> => {
    expect((await ao("open", file)).exit).toBe(0);
    const slide = readFileSync(slidePath(file, 1), "utf8");
    for (let n = 1; n <= count; n++) {
      const name = `01b${String(n).padStart(2, "0")}.md`;
      writeFileSync(join(`${file}.ao`, "slides", name), slide.replaceAll("Loom 1", `Loom ${100 + n}`));
    }
    const before = { ...deck };
    const saved = await ao("save", file);
    expect(saved.text).not.toContain("Not written");
    expect(saved.exit).toBe(0);
    return { reads: deck.reads - before.reads, looks: deck.looks - before.looks };
  };
  const file = mill();
  const one = await copies(copied(file, "one copy.pptx"), 1);
  const forty = await copies(file, SLIDES);
  expect(await reread(file, SLIDES + 1)).toContain(`Loom ${100 + SLIDES} warp ${BOXES}`);
  expect(forty.reads - one.reads).toBeLessThanOrEqual(2);
  // The copies double the deck's slides: each slide's looks are worked out once, whichever copy is made after it.
  expect(forty.looks).toBeLessThan(4 * one.looks);
});

it("reads again after a write only the parts the write changed", { timeout: 300_000 }, async () => {
  const boxes = (count: number): Edit => (slide) =>
    added(slide, Array.from({ length: count }, (_, k) => `text box · x ${(0.6 + 1.5 * k).toFixed(2)} y 6.40 w 1.40 h 0.40: Weft ${k + 1}`));
  const file = mill();
  const [two, eight] = [await readsOf(copied(file, "two.pptx"), 1, boxes(2)), await readsOf(file, 1, boxes(8))];
  // Six more boxes, all on slide 1: none of them is a reason to read the other slides again.
  expect(eight.parts - two.parts).toBeLessThan(6 * SLIDES);
});

it("works out what a deck shows once for each state of it, however many of its slides a save shows", { timeout: 300_000 }, async () => {
  const seen = async (path: string, slides: number): Promise<number> => {
    const before = deck.views;
    await readsOf(path, slides, (slide) => slide.replace(/\bLoom (\d+) warp (\d)/gu, "Telar $1 urdimbre $2"));
    return deck.views - before;
  };
  const file = mill();
  const one = await seen(copied(file, "one slide.pptx"), 1);
  expect((await seen(file, SLIDES)) - one).toBeLessThanOrEqual(2);
});
