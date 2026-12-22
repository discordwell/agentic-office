// Pieces ao draws, a timeline's steps or a row of cards, are set so that no words in them end on one short word alone,
// where a point less of size, or a step's box a little wider, avoids it: every piece alike. A line break typed in a step
// that leaves a word alone and costs a line is named with its undoing.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { layoutBody, packMetrics } from "@agentic-office/service/core/fit";
import { plainText } from "@agentic-office/service/core/pieces";
import { readDeck } from "@agentic-office/service/core/pml";
import { afterEach, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const MONTHS = ["March", "April", "May", "June", "July", "August"];

/** A new deck with `texts` as the pieces of a timeline or a row, each under a month; the save's text. */
async function drawn(form: "timeline" | "row", texts: readonly string[]): Promise<{ file: string; saved: string }> {
  const file = written("Staithe.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const steps = texts.map((t, i) => `- heading: ${MONTHS[i] ?? ""}\n  text: ${t}\n`).join("");
  const text = `# slide · layout "Title Only"\ntitle: How the staithe is mended\npieces · ${form}\n${steps}`;
  writeFileSync(join(`${file}.ao`, "slides", "01a.md"), text);
  const saved = await ao("save", file);
  expect(saved.exit).toBe(0);
  return { file, saved: saved.text };
}

interface Step {
  readonly text: string;
  readonly pt: number | undefined;
  readonly lines: number;
  readonly short: string | null;
}

/** The words under each month on slide 2: their size, the lines they take, and the short word they end on. */
function stepsOf(file: string): Step[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const deck = opened.ok ? readDeck(opened.doc) : null;
  if (deck?.ok !== true) throw new Error("the deck does not read");
  const slide = deck.model.slides[1];
  const at = slide?.pieces.findIndex((p) => p.name === "Timeline" || p.name === "Pieces") ?? -1;
  if (slide === undefined || at < 0) throw new Error("the slide has no pieces");
  return (slide.pieces[at]?.children ?? []).flatMap((p, i) => {
    const words = p.text?.paragraphs[1];
    if (p.text === null || words === undefined) return [];
    const { counts } = layoutBody(p.text, p.box, deck.model, slide, { piece: [at, i] }, packMetrics());
    const run = words.runs.find((r) => r.kind === "text");
    const size = run?.kind === "text" ? run.props.size : undefined;
    const text = plainText(words);
    return [{ text, pt: size, lines: counts[1]?.length ?? 0, short: shortWord(text, counts[1] ?? []) }];
  });
}

/** The one word of up to half the longest line's length that words laid on lines of `counts` characters end on. */
function shortWord(text: string, counts: readonly number[]): string | null {
  const last = Array.from(text).slice(-(counts.at(-1) ?? 0)).join("").trim();
  return counts.length > 1 && !/\s/u.test(last) && last.length * 2 <= Math.max(...counts) ? last : null;
}

const flags = (file: string): string[] =>
  readFileSync(slidePath(file, 2), "utf8").split("\n").flatMap((l) => (l.trim().startsWith("⚑") ? [l.trim()] : []));

const WORDS = [
  "Tenders for the piles sent out",
  "Basket weavers and northern crews trained",
  "Old boards lifted and burned",
  "Piles driven at low water",
  "New boards laid and tarred",
  "Wherries back at the staithe",
];

it("ends no step on one short word where a little less size or a wider box avoids it, all steps at one size", async () => {
  const { file, saved } = await drawn("timeline", WORDS);
  const steps = stepsOf(file);
  expect(steps.map((s) => s.text)).toEqual(WORDS);
  expect(steps.map((s) => s.short)).toEqual(WORDS.map(() => null));
  expect(new Set(steps.map((s) => s.pt)).size).toBe(1);
  expect(flags(file)).toEqual([]);
  expect(saved).toMatch(/No fault new since ao open is left in the file\.$/u);
});

it("sets a row's cards half a point smaller where that keeps a text from ending on one short word", async () => {
  const texts = ["Each pile is driven at low water, two men to it", "Old boards are lifted", "New rails are bolted on"];
  const { file } = await drawn("row", texts);
  const cards = stepsOf(file);
  expect(cards.map((c) => c.text)).toEqual(texts);
  expect(cards.map((c) => c.short)).toEqual([null, null, null]);
  expect(new Set(cards.map((c) => c.pt)).size).toBe(1);
});

it("names a line break typed in a step that leaves a word alone and costs a line", async () => {
  const { file } = await drawn("timeline", WORDS);
  const lines = stepsOf(file)[1]?.lines ?? 0;
  edit(file, 2, /northern crews trained$/u, (l) => l.replace("crews trained", "crews↵trained"));
  await ao("save", file);
  expect(flags(file)).toContain(
    '⚑ "Basket weavers and northern crews↵trained" leaves "crews" alone on a line before its ↵: take the ↵ out, and the words take a line less',
  );
  expect(stepsOf(file)[1]?.lines).toBe(lines + 1);
  edit(file, 2, /northern crews↵trained$/u, (l) => l.replace("crews↵trained", "crews trained"));
  await ao("save", file);
  expect(flags(file)).toEqual([]);
  expect(stepsOf(file)[1]?.lines).toBe(lines);
});
