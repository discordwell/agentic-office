// ao check names the lines joined to a shape that a script moved without them: PowerPoint draws them as the file stores
// them, to where the shape stood, while LibreOffice leads them to the shape. Nothing where they follow, or stood so before.
import { afterEach, expect, it } from "vitest";
import { type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { joined, step } from "./testing/flow-chart.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

async function findings(now: readonly GSlide[], old?: readonly GSlide[]): Promise<string[]> {
  const deck = (name: string, slides: readonly GSlide[]): string => written(name, smallDeck("Dye works", slides));
  const against = old === undefined ? [] : ["--against", deck("Dye works, as it was.pptx", old)];
  const { text } = await runAo(["check", deck("Dye works.pptx", now), ...against], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

/** Two steps and a third at `wring`, each led to the next; the line to the third ends at the height `led`. */
const chart = (wring: number, led: number, more: readonly GPiece[] = [], drawn: { readonly look?: string } = {}): GSlide => ({
  layout: "Title Only",
  pieces: [
    titleOf("From vat to line"),
    step("Steep", 1, 2),
    step("Rinse", 4, 2),
    step("Wring", 7, wring),
    joined("Steep", "Rinse", [2.6, 2.4, 1.4, 0], drawn),
    joined("Rinse", "Wring", [5.6, 2.4, 1.4, led + 0.4 - 2.4], drawn),
    ...more,
  ],
});

it("names the line that still ends where its shape stood", async () => {
  expect(await findings([chart(4, 2)], [chart(2, 2)])).toEqual([
    '- slide 1 "From vat to line": the line joined to "Wring" does not reach it, by 2.0 in: PowerPoint draws a line where the file stores it. LibreOffice leads it to the shape, so its pages do not show this. Lead it to where its shape stands now (python-pptx: call begin_connect(shape, side) or end_connect(shape, side) on it again, which moves that end; side 0 is the top, 1 the left, 2 the bottom, 3 the right).',
  ]);
});

it("says nothing where the line went with its shape, or did not reach it before either", async () => {
  expect(await findings([chart(4, 4)], [chart(2, 2)])).toEqual([]);
  expect(await findings([chart(4, 2)], [chart(4, 2)])).toEqual([]);
});

it("names a line of a new deck that ends clear of its shape", async () => {
  expect(await findings([chart(4, 2)])).toEqual([expect.stringContaining('the line joined to "Wring" does not reach it, by 2.0 in')]);
  expect(await findings([chart(4, 4)])).toEqual([]);
});

it("does not take a line left behind for one that leads to the new box in its way", async () => {
  // The line to "Wring" is left at the height of the new box.
  const said = await findings([chart(4, 2, [step("Press", 7, 2)])], [chart(2, 2)]);
  expect(said).toContainEqual(expect.stringContaining('the new box "Press" has no arrow to or from it, where arrows join every other box'));
  const plain = { look: '<a:ln w="12700"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:ln>' };
  expect(await findings([chart(4, 4, [step("Press", 7, 2)], plain)], [chart(2, 2, [], plain)])).toEqual([expect.stringContaining('the new box "Press" has no line to or from it, where lines join every other box. Draw the lines that lead to it and on.')]);
});

it("names a copied line that ends at a new box and is joined to the old one, and does not call the box unjoined", async () => {
  const copied = [step("Press", 7, 4), joined("Rinse", "Wring", [5.6, 2.4, 1.4, 2])];
  expect(await findings([chart(2, 2, copied)], [chart(2, 2)])).toEqual([
    '- slide 1 "From vat to line": the line that ends at "Press" is joined to "Wring", as the line it was copied from. LibreOffice draws it to that one, and PowerPoint does once somebody moves a shape. Join it to the shape it stands at (python-pptx: end_connect(shape, side), side 0 the top, 1 the left, 2 the bottom, 3 the right).',
  ]);
  expect(await findings([chart(2, 2, [step("Press", 7, 4), joined("Rinse", "Press", [5.6, 2.4, 1.4, 2])])], [chart(2, 2)])).toEqual([]);
});
