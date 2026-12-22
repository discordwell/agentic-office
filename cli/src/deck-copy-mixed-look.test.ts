// A new shape's words, typed in no bold, take the look most of the copied shape's words have: a number set bold before
// them is that number's look and not the new line's. Words that are all bold in the shape copied are bold in the new one.
import { afterEach, expect, it } from "vitest";
import type { GPiece } from "@agentic-office/bench/generator/pptx";
import { ao, pieceAdded, reread } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { chartOpened, step } from "./testing/flow-chart.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

type Runs = readonly { readonly text: string; readonly size: number; readonly bold?: boolean }[];
const box = (runs: Runs): GPiece => {
  const plain = step(runs.map((r) => r.text).join(""), 1, 2);
  return plain.kind === "shape" ? { ...plain, body: { paras: [{ runs: [...runs] }] } } : plain;
};

async function lineOfNew(runs: Runs, words: string): Promise<{ line: string; runs: string }> {
  const file = await chartOpened([box(runs)]);
  pieceAdded(file, 1, `rounded rectangle · x 5.00 y 2.00 w 1.60 h 0.80: ${words}`);
  const { exit, text } = await ao("save", file);
  expect(text).not.toMatch(/not written/iu);
  expect(exit).toBe(0);
  const line = (await reread(file, 1)).split("\n").find((l) => l.includes(" x 5.00 ")) ?? "";
  const sp = deckPart(file, "/ppt/slides/slide1.xml").split("<p:sp>").at(-1) ?? "";
  return { line: line.slice(line.lastIndexOf(": ") + 2), runs: /<a:rPr\b[^>]*>/u.exec(sp)?.[0] ?? "" };
}

it("takes no bold from a number set apart before the copied words", async () => {
  const made = await lineOfNew([{ text: "1 ", size: 16, bold: true }, { text: "Card the wool", size: 12 }], "Stop at noon");
  expect(made.line).toBe("Stop at noon");
  expect(made.runs).toContain('sz="1200"');
  expect(made.runs).not.toContain('b="1"');
});

it("keeps the bold that all the copied words have", async () => {
  const made = await lineOfNew([{ text: "Card the wool", size: 12, bold: true }], "Stop at noon");
  expect(made.runs).toContain('b="1"');
});
