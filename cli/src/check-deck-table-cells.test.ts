// ao check on a deck's table whose cells no longer fit together since a row or a column went by its XML.
import { afterEach, expect, it } from "vitest";
import { box, type GSlide } from "@agentic-office/bench/generator/pptx";
import { checkLines } from "./testing/check-lines.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const COSTS = [["Season", "What", "Paid"], ["Winter", "Pruning", "yes"], ["", "Stakes", "no"], ["Summer", "Water", "yes"], ["", "Nets", "no"]];
const slide: GSlide = { layout: "Title Only", pieces: [titleOf("What it cost"), { kind: "table", name: "Costs", box: box(1, 2, 9, 2.5), rows: COSTS }] };
const edited = (deck: Uint8Array, change: (xml: string) => string): Uint8Array => partsRewritten(deck, (d) => d.slides.map((s) => s.part), change);
const TR = /<a:tr [^>]*>.*?<\/a:tr>/gsu;

/** The table with "Winter" and "Summer" each merged over two rows. */
const merged = edited(smallDeck("Orchard", [slide]), (xml) => {
  let row = 0;
  return xml.replace(TR, (tr) => {
    row++;
    return row === 1 ? tr : tr.replace("<a:tc>", row % 2 === 0 ? '<a:tc rowSpan="2">' : '<a:tc vMerge="1">');
  });
});
/** Without its row `n`, the first being 1. */
const without = (n: number): Uint8Array => {
  let row = 0;
  return edited(merged, (xml) => xml.replace(TR, (tr) => (++row === n ? "" : tr)));
};
const SLIDE = '- slide 1 "What it cost": the table "Costs"';

it("names a merged cell that reaches over the row of another since one under it went", async () => {
  expect(await checkLines(without(3), merged)).toEqual([`${SLIDE} has a merged cell, "Winter", that reaches over the row "Summer | Water | yes" and hides "Summer" there: a row was taken out from under it. Take rowSpan off it.`]);
});

it("names a row that lost the merged cell it was part of, with the words it showed", async () => {
  expect(await checkLines(without(2), merged)).toEqual([`${SLIDE} has a row, "Stakes | no", whose cell 1 shows nothing where it showed "Winter": the merged cell began in a row that is gone. Take vMerge off that cell and write those words in it.`]);
});

it("names a width that no cell stands under, and a row with fewer cells than the others", async () => {
  const plain = smallDeck("Orchard", [slide]);
  const narrow = edited(plain, (xml) => xml.replace(TR, (tr) => tr.replace(/<a:tc>.*?<\/a:tc>/su, "")));
  expect(await checkLines(narrow, plain)).toContainEqual(`${SLIDE} states 3 column widths for rows of 2 cells, and LibreOffice shows an empty column at its right. Take the width of what is gone, an <a:gridCol>, out of its <a:tblGrid>.`);
  const short = edited(plain, (xml) => xml.replace(/<a:tc>(?:(?!<\/a:tc>).)*Nets.*?<\/a:tc>/su, ""));
  expect(await checkLines(short, plain)).toContainEqual(`${SLIDE} has fewer cells in row 5 than in the others. Give each row a cell for each column, an empty one where it has nothing to show.`);
});

it("says nothing of merged cells that fit, nor of what stood so", async () => {
  expect(await checkLines(merged, smallDeck("Orchard", [slide]))).toEqual([]);
  expect(await checkLines(without(2), without(2))).toEqual([]);
});
