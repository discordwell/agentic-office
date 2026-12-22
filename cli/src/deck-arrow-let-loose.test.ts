// A shape taken out lets go of the arrows that joined it in the same save: each stays where it is drawn and names no
// shape that is gone, one glued to a group by the group's own number too, and the deletion's line says which end free.
// An arrow led elsewhere in that save is not named, and one that came naming no shape is left so.
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { anchorAt, chartOpened, connectorsIn, joined, step } from "./testing/flow-chart.ts";

afterEach(removeCopies);

const at = (file: string, words: string): string => anchorAt(file, new RegExp(`: ${words}$`, "u"));
const cardOf = (children: readonly GPiece[]): GPiece => ({ kind: "group", name: "Card", box: box(4, 2, 1.6, 2), children });
/** The slide's file without the line of `anchor` and those indented under it. */
function without(file: string, anchor: string): void {
  const path = slidePath(file, 1);
  const lines = readFileSync(path, "utf8").split("\n");
  const from = lines.findIndex((l) => l.startsWith(`${anchor} `));
  const to = lines.findIndex((l, i) => i > from && !l.startsWith(" "));
  writeFileSync(path, [...lines.slice(0, from), ...lines.slice(to)].join("\n"));
}
const deletion = (text: string, anchor: string): string => text.split("\n").find((l) => l.includes(`${anchor} `) && l.includes(" deleted")) ?? "";
const glueIn = (xml: string | undefined): string[] => xml?.match(/<a:(?:st|end)Cxn [^>]*>/gu) ?? [];
const placeIn = (xml: string | undefined): string | undefined => /<a:xfrm[^]*?<\/a:xfrm>/u.exec(xml ?? "")?.[0];

it("says on a deleted box's line which arrows end free, and leaves them where they are drawn", async () => {
  const file = await chartOpened([
    ...[step("card the wool", 1, 2), step("wet the felt", 4, 2), step("roll the mat", 7, 2)],
    joined("card the wool", "wet the felt", [2.6, 2.4, 1.4, 0]),
    joined("wet the felt", "roll the mat", [5.6, 2.4, 1.4, 0]),
  ]);
  const wet = at(file, "wet the felt");
  const [into, out] = [anchorAt(file, / arrow from \{\w+\} right to \{\w+\} left · x 2\.60/u), anchorAt(file, / arrow .* x 5\.60/u)];
  const was = connectorsIn(file).map(placeIn);
  without(file, wet);
  const { exit, text } = await ao("save", file);
  expect(exit).toBe(0);
  expect(deletion(text, wet)).toMatch(new RegExp(`deleted; arrows ${into} and ${out}, which it joined, end free there$`.replace(/[{}]/gu, "\\$&"), "u"));
  expect(connectorsIn(file).map(placeIn)).toEqual(was);
  expect(connectorsIn(file).map((x) => glueIn(x).length)).toEqual([1, 1]);
});

it("lets go of an arrow glued to a group by the group's own number", async () => {
  const file = await chartOpened([
    step("card the wool", 1, 2),
    cardOf([step("wet the felt", 4, 2), step("dry it flat", 4, 3.2)]),
    joined("Card", "card the wool", [2.6, 2.4, 1.4, 0], { sites: [1, 3], flipH: true }),
  ]);
  const group = anchorAt(file, /^\{\w+\} group /u);
  const arrow = anchorAt(file, / arrow /u);
  const [was] = connectorsIn(file);
  expect(glueIn(was)).toHaveLength(2);
  without(file, group);
  const { exit, text } = await ao("save", file);
  expect(exit).toBe(0);
  expect(deletion(text, group)).toMatch(new RegExp(`deleted; arrow ${arrow}, which it joined, ends free there$`.replace(/[{}]/gu, "\\$&"), "u"));
  const [now] = connectorsIn(file);
  expect(glueIn(now)).toHaveLength(1);
  expect(now).not.toContain("<a:stCxn");
  expect(placeIn(now)).toBe(placeIn(was));
});

it("does not call an arrow free that the same save leads to another box", async () => {
  const file = await chartOpened([
    ...[step("card the wool", 1, 2), step("wet the felt", 4, 2), step("roll the mat", 7, 2)],
    joined("card the wool", "wet the felt", [2.6, 2.4, 1.4, 0]),
  ]);
  const [card, wet, roll] = [at(file, "card the wool"), at(file, "wet the felt"), at(file, "roll the mat")];
  without(file, wet);
  const path = slidePath(file, 1);
  writeFileSync(path, readFileSync(path, "utf8").replace(/ arrow from \{\w+\} right to \{\w+\} left/u, ` arrow from ${card} to ${roll}`));
  const { exit, text } = await ao("save", file);
  expect(exit).toBe(0);
  expect(deletion(text, wet)).toMatch(/ deleted$/u);
  expect(glueIn(connectorsIn(file)[0])).toHaveLength(2);
});

it("leaves an arrow that came naming a shape the slide does not hold, and says nothing of it", async () => {
  const file = await chartOpened([
    ...[step("card the wool", 1, 2), step("wet the felt", 4, 2)],
    joined("no such box", "card the wool", [2.6, 2.4, 1.4, 0]),
  ]);
  const [was] = connectorsIn(file);
  const wet = at(file, "wet the felt");
  without(file, wet);
  const { exit, text } = await ao("save", file);
  expect(exit).toBe(0);
  expect(deletion(text, wet)).toMatch(/ deleted$/u);
  expect(connectorsIn(file)[0]).toBe(was);
});
