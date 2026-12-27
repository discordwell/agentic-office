// ao check on a card that somebody took off a slide with all that stood on it, and on a text that went from a card alone.
import { afterEach, expect, it } from "vitest";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { checkLines } from "./testing/check-lines.ts";
import { removeCopies } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const CARDS = [["£520", "Oak, one day of work"], ["£640", "Steel, five days of work"], ["£910", "Bronze, ten days of work"]] as const;
const words = (name: string, x: number, y: number, w: number, h: number, text: string): GPiece => ({ kind: "shape", name, textBox: true, box: box(x, y, w, h), body: { paras: [{ runs: [{ text, size: 16 }] }] } });
/** A slide with a card for each offer: its ground, its price and what it is. */
const deck = (title: string, ...left: readonly (readonly [number, boolean, boolean, boolean])[]): Uint8Array =>
  smallDeck("The rail", [
    { layout: "Title Only", pieces: [titleOf("A rail for the slip"), words("Plan", 1, 2, 9, 1, "The plan for the committee")] },
    {
      layout: "Title Only",
      pieces: [
        titleOf(title),
        ...left.flatMap(([k, ground, price, what]): GPiece[] => [
          ...(ground ? [{ kind: "shape", name: `Card ${k + 1}`, geom: "rect", fill: { rgb: "E6EFEA" }, box: box(0.8 + k * 4, 2, 3.8, 3) } as const] : []),
          ...(price ? [words(`Price ${k + 1}`, 1 + k * 4, 2.2, 3.4, 0.7, CARDS[k]?.[0] ?? "")] : []),
          ...(what ? [words(`Words ${k + 1}`, 1 + k * 4, 3.1, 3.4, 1.2, CARDS[k]?.[1] ?? "")] : []),
        ]),
      ],
    },
  ]);
const three = deck("Three offers", [0, true, true, true], [1, true, true, true], [2, true, true, true]);

it("says nothing of the words on a card that went whole while the others stand", async () => {
  expect(await checkLines(deck("Two offers", [0, true, true, true], [1, true, true, true]), three)).toEqual([]);
});

it("names the price that went from a card which stands", async () => {
  const said = await checkLines(deck("Three offers", [0, true, true, true], [1, true, true, true], [2, true, false, true]), three);
  expect(said).toContainEqual(expect.stringContaining('the text box "£910" is gone'));
});
