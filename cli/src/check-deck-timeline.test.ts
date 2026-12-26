// ao check passes over a timeline's line that runs through the middle of its own marks, and names one that runs through
// a shape with words, each shape by what it is or by its own words.
import { afterEach, expect, it } from "vitest";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { joined } from "./testing/flow-chart.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

/** A mark of a timeline, 0.2 in wide, its middle at `x` and 4 in down. */
const mark = (name: string, x: number, words?: string): GPiece => ({
  kind: "shape",
  name,
  geom: "ellipse",
  box: box(x - 0.1, 3.9, 0.2, 0.2),
  ...(words === undefined ? {} : { body: { paras: [{ runs: [{ text: words, size: 8 }] }] } }),
});
const label = (text: string, x: number): GPiece => ({
  kind: "shape",
  name: `Date ${text}`,
  textBox: true,
  box: box(x - 0.8, 2.6, 1.6, 0.6),
  body: { paras: [{ runs: [{ text, size: 14 }] }] },
});

/** A timeline of four marks and their dates, drawn as one group: its line is joined to the first and the last. */
const timeline = (third?: string): GPiece => ({
  kind: "group",
  name: "Timeline",
  box: box(0.6, 2.6, 11.4, 1.5),
  children: [
    joined("Mark 1", "Mark 4", [1.5, 4, 9.6, 0], { sites: [6, 2] }),
    ...["Dredging ends", "Piles are in", "Deck is laid", "Paint is dry"].flatMap((text, k) => [
      mark(`Mark ${k + 1}`, [1.4, 4, 7.5, 11.2][k] ?? 0, k === 2 ? third : undefined),
      label(text, [1.4, 4, 7.5, 11.2][k] ?? 0),
    ]),
  ],
});

async function lines(third?: string): Promise<string[]> {
  const deck = (name: string, pieces: readonly GPiece[]): string =>
    written(name, smallDeck("The new quay", [{ layout: "Title Only", pieces: [titleOf("When the quay is ready"), ...pieces] }]));
  const { text } = await runAo(["check", deck("Quay.pptx", [timeline(third)]), "--against", deck("Quay, before.pptx", [])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && l.includes("runs through"));
}

it("says nothing of a timeline's line that runs through its marks", async () => {
  expect(await lines()).toEqual([]);
});

it("names a line through a shape with words, and its ends by what they are, not by the words of the shape after them", async () => {
  const [said, ...rest] = await lines("3");
  expect(rest).toEqual([]);
  expect(said).toMatch(/from the (?:oval|ellipse) right to the (?:oval|ellipse) left: it runs through "3"\./u);
  expect(said).not.toContain("Dredging");
});
