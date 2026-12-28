// ao check on words of a deck that run past their box: the size or the paragraphs that keep them inside, or the height
// that a row of boxes takes and how far what stands under it moves. Each, done as said, leaves nothing to say. Words past
// a box that nobody sees, clear of all else, are no fault.
import { afterEach, expect, it } from "vitest";
import { box, type GPiece, type GRun } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

async function findings(pieces: readonly GPiece[], title = titleOf("Work before the frost")): Promise<string[]> {
  const deck = smallDeck("Orchard", [{ layout: "Title Only", pieces: [title, ...pieces] }]);
  const { text } = await runAo(["check", written("Orchard.pptx", deck)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const INK = { rgb: "14304A" };
const WHITE = { rgb: "FFFFFF" };
const JOBS = ["Prune the pears", "Lime the lower beds, mend the fence by the brook and carry the ladders in before the first hard frost of the year", "Store the apples"];
/** Three cards in a row, `h` high, with their texts at `size`, and a line of words under each at `y`. */
const cards = (h: number, y: number, size = 18): GPiece[] =>
  JOBS.flatMap((text, k): GPiece[] => [
    { kind: "shape", name: `Job ${k + 1}`, geom: "rect", fill: INK, box: box(0.8 + 4 * k, 2, 3.6, h), body: { paras: [{ runs: [{ text, size: k === 1 ? size : 18, color: WHITE }] }] } },
    { ...boxOf(`When ${k + 1}`, y, "In November", { size: 14, color: INK }), box: box(0.8 + 4 * k, y, 3.6, 0.5) },
  ]);

it("names the height that a row of boxes takes for the words of one, with how far the pieces under it move, or the size", async () => {
  const [said = "", ...rest] = await findings(cards(1, 3.2));
  expect(rest).toEqual([]);
  const m = /its words run [\d.]+ in past their box\. Set its height, and that of the 2 boxes beside it, at ([\d.]+) in, not 1\.00 in, and move all that stands lower on the slide, but a footer, down ([\d.]+) in, which keeps its words at their size; or set its text at (\d+) pt, not 18 pt, to keep its words inside\.$/u.exec(said);
  const [h = 0, down = 0, pt = 0] = (m ?? []).slice(1).map(Number);
  expect({ said, taller: h > 1, lower: down > 0, smaller: pt < 18 && pt > 0 }).toEqual({ said: expect.stringContaining("Set its height"), taller: true, lower: true, smaller: true });
  expect(await findings(cards(h, 3.2 + down))).toEqual([]);
  expect(await findings(cards(1, 3.2, pt))).toEqual([]);
});

it("asks for no taller row where a piece beside it reaches further down, which would stay while the others move", async () => {
  const lane: GPiece = { kind: "shape", name: "Lane", geom: "rect", fill: { rgb: "E7E6E6" }, box: box(12.6, 1.9, 0.5, 3) };
  expect(await findings([...cards(1, 3.2), lane])).toEqual([expect.stringMatching(/in past their box\. Set its text at \d+ pt, not 18 pt, to keep its words inside\.$/u)]);
});

it("asks small print for a larger box alone, and says nothing of a smaller size, which it has not tried", async () => {
  const lane: GPiece = { kind: "shape", name: "Lane", geom: "rect", fill: { rgb: "E7E6E6" }, box: box(12.6, 1.9, 0.5, 3) };
  const print = (size: number): GPiece => ({ kind: "shape", name: "Job", geom: "rect", fill: INK, box: box(0.8, 2, 3.6, 0.45), body: { paras: [{ runs: [{ text: JOBS[1] ?? "", size, color: WHITE }] }] } });
  const under: GPiece = { ...boxOf("When", 2.6, "In November", { size: 14, color: INK }), box: box(0.8, 2.6, 3.6, 0.5) };
  expect(await findings([print(11), under, lane])).toEqual([expect.stringMatching(/in past their box\. Give it a larger box, or move part of its words to another slide, to keep its words inside\.$/u)]);
  expect(await findings([print(16), under, lane])).toEqual([expect.stringMatching(/in past their box\. No text size down to 12 pt fits; give it a larger box,/u)]);
});

it("leaves words on a panel that run past a text box nobody sees and stay clear of all, and names them where they meet a piece", async () => {
  const note = { ...boxOf("Note", 2, "Ask at the gate for the key to the upper shed, and leave it there at night", { size: 18, color: INK }), box: box(1, 2, 3, 0.5) };
  const panel: GPiece = { kind: "shape", name: "Panel", geom: "rect", fill: { rgb: "F3F1EC" }, box: box(0.8, 1.8, 6, 3) };
  const under: GPiece = { kind: "shape", name: "Plan", geom: "rect", fill: { rgb: "E7E6E6" }, box: box(1, 2.6, 3, 1) };
  expect(await findings([panel, note])).toEqual([]);
  expect(await findings([panel, under, note])).toEqual([expect.stringMatching(/^- slide 1, text box "Ask at the gate[^"]*": its words run [\d.]+ in past their box\./u)]);
});

it("names the size for words in a box that states none", async () => {
  const card = (look: Omit<GRun, "text">): GPiece[] => [
    { kind: "shape", name: "Job", geom: "rect", fill: INK, box: box(1, 2, 3.6, 0.9), body: { paras: [{ runs: [{ text: JOBS[1] ?? "", color: WHITE, ...look }] }] } },
    { kind: "shape", name: "Lane", geom: "rect", fill: { rgb: "E7E6E6" }, box: box(0.7, 1.8, 0.2, 5) },
    { ...boxOf("When", 3, "In November", { size: 14, color: INK }), box: box(1, 3, 3.6, 0.5) },
  ];
  const [said = "", ...rest] = await findings(card({}));
  expect(rest).toEqual([]);
  const pt = Number(/its words run [\d.]+ in past their box\. Set its text at (\d+) pt, to keep its words inside\.$/u.exec(said)?.[1] ?? 0);
  expect({ said, pt: pt > 0 }).toEqual({ said: expect.stringContaining("Set its text at"), pt: true });
  expect(await findings(card({ size: pt }))).toEqual([]);
});

it("is silent on a slide's number broken in the box where the deck as it was broke one as long, and names a longer one", async () => {
  const deck = (n: string): string => {
    const number = { ...boxOf("Number", 2, n, { size: 72, color: INK }), box: box(1, 2, 0.9, 2.6) };
    return written("Orchard.pptx", smallDeck("Orchard", [{ layout: "Title Only", pieces: [titleOf("Work before the frost"), number] }]));
  };
  const against = async (now: string): Promise<string[]> => {
    const { text } = await runAo(["check", deck(now), "--against", deck("38")], { PATH: "" });
    return text.split("\n").filter((l) => l.startsWith("- "));
  };
  expect(await against("21")).toEqual([]);
  expect(await against("214")).toEqual([expect.stringMatching(/^- slide 1, text box "214": its word "214" is broken over two lines\./u)]);
});

it("says nothing of words that take a second line by a hair, which PowerPoint may set on one, or of words on a line, which has no box", async () => {
  const card = (w: number): GPiece => ({
    kind: "shape", name: "Card", geom: "rect", fill: INK, box: box(1, 2, w, 0.5),
    body: { paras: [{ runs: [{ text: "Tariff for Tandem Tours", size: 18, font: "Arial", color: WHITE }] }] },
  });
  // The words take 2.63 in and the box's margins 0.20 in.
  expect(await findings([card(2.81)])).toEqual([]);
  expect(await findings([card(2.5)])).toEqual([expect.stringMatching(/its words run [\d.]+ in past their box/u)]);
  const line: GPiece = { kind: "shape", name: "Rule", geom: "line", line: INK, box: box(1, 2, 5, 0), body: { paras: [{ runs: [{ text: "Low water", size: 18, color: INK }] }] } };
  expect(await findings([line])).toEqual([]);
});

it("says of a title whose width alone a script has set that its box has no height, and to give it its whole place", async () => {
  const flat = (text: string): Promise<string[]> => findings([], { ...titleOf(text), box: box(0, 0, 6, 0) });
  const said = expect.stringMatching(/^- slide 1, title "[^"]+": its box is 0 in high, so its words stand outside it\. Set its left, top, width and height, all four: /u);
  expect(await flat("Harvest supper")).toEqual([said]);
  expect(await flat("What the harvest supper costs the parish this autumn, and who gives what towards it")).toEqual([said]);
  expect(await findings([], { ...titleOf("Harvest supper"), box: box(1, 0.5, 6, 1) })).toEqual([]);
});

it("names words that take a line more than their box holds where a long line of them is a word too long, by more than close-set letters save in so many", async () => {
  const lines = ["From the first night of frost the ladders stay in the long barn, and the gate is shut", "The pears are pruned by then", "The apples are stored"];
  const rules = (w: number): GPiece => ({
    kind: "shape", name: "Rules", geom: "rect", fill: INK, box: box(1, 2, w, 1.35),
    body: { paras: lines.map((text) => ({ runs: [{ text, size: 24, color: WHITE }] })) },
  });
  // The first line takes 10.94 in and the box's margins 0.20 in: 1.4 % too long for the one box, 0.4 % for the other.
  expect(await findings([rules(10.99)])).toEqual([expect.stringMatching(/^- slide 1, .*"From the first night.*: its words run 0\.35 in past their box\./u)]);
  expect(await findings([rules(11.1)])).toEqual([]);
});
