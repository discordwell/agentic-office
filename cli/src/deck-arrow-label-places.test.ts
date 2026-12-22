// The words typed on a new arrow's line stand where they can be read, by the arrow they are of: on no box, on no other
// words, under no arrow, their own arrow's later runs with them, and on the slide. By boxes too close for that they
// stand past the two, and where nothing is free on the slide's own colour at the arrow's middle.
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { anchorAt, beside, chartOpened, connectorsIn, joined, lineIn, step } from "./testing/flow-chart.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

const at = (file: string, words: string): string => anchorAt(file, new RegExp(`: ${words}$`, "u"));
interface Box {
  readonly x: number;
  readonly y: number;
  readonly r: number;
  readonly b: number;
}
/** The box of the words `words`, as the file read anew shows it. */
async function boxOf(file: string, words: string): Promise<Box> {
  const line = await lineIn(file, new RegExp(`text box .*: ${words}$`, "u"));
  const [, x, y, w, h] = (/ x (\S+) y (\S+) w (\S+) h (\S+)/u.exec(line) ?? []).map(Number);
  expect(line).not.toBe("");
  return { x: x ?? 0, y: y ?? 0, r: (x ?? 0) + (w ?? 0), b: (y ?? 0) + (h ?? 0) };
}
/** How much of an inch two boxes share, across or down, whichever is less; none or less where they are apart. */
const shared = (a: Box, b: Box): number => Math.min(Math.min(a.r, b.r) - Math.max(a.x, b.x), Math.min(a.b, b.b) - Math.max(a.y, b.y));
/** What of a text box holds no words: its insets. */
const BARE = 0.06;
async function save(file: string, line: string): Promise<void> {
  pieceAdded(file, 1, line);
  const { exit, text } = await ao("save", file);
  expect(text).not.toContain("Not written");
  expect(exit).toBe(0);
}

const four = (): Promise<string> =>
  chartOpened([step("card the wool", 1, 2), step("wet the felt", 4, 2), step("roll the mat", 8, 2), step("dry it flat", 4, 4)]);

it("keeps them off the run their own arrow turns into", async () => {
  // Out of the right of the first box and down into the second, so the start of its first run ends at the turn.
  const file = await chartOpened([step("card the wool", 1, 2), step("dry it flat", 2.2, 4)]);
  await save(file, `arrow from ${at(file, "card the wool")} right to ${at(file, "dry it flat")} top · elbow: if it is wet`);
  const words = await boxOf(file, "if it is wet");
  expect(words.x >= 3 - BARE || words.r <= 3 + BARE || words.b <= 2.4 + BARE).toBe(true);
  expect(shared(words, { x: 1, y: 2, r: 2.6, b: 2.8 })).toBeLessThanOrEqual(BARE);
  expect(await lineIn(file, /: if it is wet$/u)).toContain("beside {");
});

it("keeps them off another arrow's run", async () => {
  const file = await chartOpened([
    step("card the wool", 1, 3),
    step("wet the felt", 5, 3),
    step("roll the mat", 2.4, 1),
    step("dry it flat", 2.4, 5),
    joined("roll the mat", "dry it flat", [3.2, 1.8, 0, 3.2], { sites: [2, 0] }),
  ]);
  await save(file, `arrow from ${at(file, "card the wool")} to ${at(file, "wet the felt")}: when it is all dry`);
  const words = await boxOf(file, "when it is all dry");
  expect(words.x >= 3.2 - BARE || words.r <= 3.2 + BARE).toBe(true);
  expect(await lineIn(file, /: when it is all dry$/u)).toContain("beside {");
});

it("puts them past two boxes too close for them, over none", async () => {
  const file = await chartOpened([step("card the wool", 1, 3), step("wet the felt", 2.8, 3), step("roll the mat", 4.6, 3)]);
  await save(file, `arrow from ${at(file, "card the wool")} to ${at(file, "wet the felt")}: patio`);
  const words = await boxOf(file, "patio");
  for (const x of [1, 2.8, 4.6]) expect(shared(words, { x, y: 3, r: x + 1.6, b: 3.8 })).toBeLessThanOrEqual(BARE);
  expect((words.x + words.r) / 2).toBeCloseTo(2.7, 1);
  expect(3 - words.b).toBeLessThan(0.1);
});

it("writes them past two boxes that touch, whose arrow has no length", async () => {
  const file = await chartOpened([step("card the wool", 1, 3), step("wet the felt", 2.6, 3)]);
  await save(file, `arrow from ${at(file, "card the wool")} right to ${at(file, "wet the felt")} left · straight: patio`);
  const words = await boxOf(file, "patio");
  expect((words.x + words.r) / 2).toBeCloseTo(2.6, 1);
  expect(words.b <= 3 + BARE || words.y >= 3.8 - BARE).toBe(true);
  expect(await lineIn(file, /: patio$/u)).toContain("beside {");
});

it("writes them on the slide's colour at the arrow's middle where nothing is free", async () => {
  const wall = (x: number, y: number, w: number, h: number): GPiece => ({ kind: "shape", name: "wall", box: box(x, y, w, h), fill: { rgb: "E8EEF5" } });
  const file = await chartOpened([
    ...[wall(0.4, 1.6, 6, 1.35), wall(0.4, 3.85, 6, 1.4)],
    step("card the wool", 1, 3),
    step("wet the felt", 2.8, 3),
  ]);
  await save(file, `arrow from ${at(file, "card the wool")} to ${at(file, "wet the felt")}: patio`);
  const words = await boxOf(file, "patio");
  expect((words.x + words.r) / 2).toBeCloseTo(2.7, 1);
  expect(Math.min(Math.abs(words.b - 3.4), Math.abs(words.y - 3.4))).toBeLessThan(0.05);
  expect(deckPart(file, "/ppt/slides/slide1.xml")).toMatch(/<a:solidFill><a:schemeClr val="bg1"\/><\/a:solidFill><\/p:spPr>(?:(?!<\/p:sp>)[^])*<a:t>patio/u);
});

it("takes a lane for no box in their way, and stands inside one", async () => {
  const lane = (name: string, y: number): GPiece => ({ kind: "shape", name, box: box(0.4, y, 9, 2), fill: { rgb: "EEF3EA" } });
  const file = await chartOpened([lane("above", 1.6), lane("below", 3.6), step("card the wool", 1, 2.2), step("dry it flat", 4, 4.2)]);
  await save(file, `arrow from ${at(file, "card the wool")} to ${at(file, "dry it flat")}: when dry`);
  const words = await boxOf(file, "when dry");
  expect(words.b <= 3.6 + BARE || words.y >= 3.6 - BARE).toBe(true);
  const xml = deckPart(file, "/ppt/slides/slide1.xml");
  expect(xml).toMatch(/<a:noFill\/><\/p:spPr>(?:(?!<\/p:sp>)[^])*<a:t>when dry/u);
});

it("makes a box for two lines as wide as the longer and as high as both", async () => {
  const file = await chartOpened([step("card the wool", 1, 2), step("wet the felt", 5, 2)]);
  await save(file, `arrow from ${at(file, "card the wool")} to ${at(file, "wet the felt")}: late in the day↵again`);
  const words = await boxOf(file, "late in the day↵again");
  expect(words.r - words.x).toBeLessThan(1.4);
  expect(words.b - words.y).toBeGreaterThan(0.45);
  expect(words.b).toBeLessThanOrEqual(2.4 + BARE);
});

it("puts words typed on an arrow that stands beside it as it is drawn", async () => {
  const bend = { geom: "bentConnector3", adjusts: [20_000] };
  const file = await chartOpened([
    step("card the wool", 1, 2),
    step("dry it flat", 5, 4),
    joined("card the wool", "dry it flat", [2.6, 2.4, 2.4, 2], bend),
    beside("Yes", 7, 6),
  ]);
  const [was] = connectorsIn(file);
  edit(file, 1, / arrow from /u, (l) => `${l}: when dry`);
  const { exit, text } = await ao("save", file);
  expect(text).not.toContain("Not written");
  expect(exit).toBe(0);
  expect(connectorsIn(file)[0]).toBe(was);
  expect(await lineIn(file, /: when dry$/u)).toContain("beside {");
});

/** A small text box beside a connector on a fill of its own. */
const onFill = (text: string, x: number, y: number, rgb: string): GPiece => ({
  kind: "shape",
  name: `Label ${text}`,
  textBox: true,
  box: box(x, y, 0.5, 0.3),
  fill: { rgb },
  body: { paras: [{ runs: [{ text, size: 11 }] }] },
});
/** The XML of the text box that holds `words`. */
const xmlOf = (file: string, words: string): string =>
  (deckPart(file, "/ppt/slides/slide1.xml").match(/<p:sp>[^]*?<\/p:sp>/gu) ?? []).find((x) => x.includes(`<a:t>${words}`)) ?? "";

it("stands them at the middle of a short arrow between two boxes, an elbow that runs straight too, with no fill", async () => {
  const file = await chartOpened([step("card the wool", 1, 2), step("wet the felt", 1, 3.08), step("roll the mat", 1, 4.16)]);
  const [a, b, c] = [at(file, "card the wool"), at(file, "wet the felt"), at(file, "roll the mat")];
  await save(file, `arrow from ${a} to ${b} · elbow: patio\narrow from ${b} to ${c}: yard`);
  for (const [words, mid] of [["patio", 2.94], ["yard", 4.02]] as const) {
    const now = await boxOf(file, words);
    expect((now.y + now.b) / 2).toBeCloseTo(mid, 1);
    expect(now.x).toBeGreaterThanOrEqual(1.8);
    expect(xmlOf(file, words)).toContain("<a:noFill/>");
  }
});

it("knows words past two boxes too close for them as their arrow's, and moves them with the boxes", async () => {
  const file = await chartOpened([step("card the wool", 1, 3), step("wet the felt", 2.8, 3)]);
  await save(file, `arrow from ${at(file, "card the wool")} to ${at(file, "wet the felt")}: patio`);
  expect(await lineIn(file, /: patio$/u)).toContain("beside {");
  const was = await boxOf(file, "patio");
  edit(file, 1, /: card the wool$/u, (l) => l.replace(" y 3.00", " y 5.00"));
  edit(file, 1, /: wet the felt$/u, (l) => l.replace(" y 3.00", " y 5.00"));
  expect((await ao("save", file)).exit).toBe(0);
  const now = await boxOf(file, "patio");
  expect(now.y - was.y).toBeCloseTo(2, 1);
  expect(now.x).toBeCloseTo(was.x, 1);
});

it("stands them on their arrow, on a fill, where the words of the slide's other arrows do", async () => {
  const file = await chartOpened([
    ...[step("card the wool", 1, 2), step("wet the felt", 4.4, 2), step("roll the mat", 7.8, 2)],
    joined("card the wool", "wet the felt", [2.6, 2.4, 1.8, 0]),
    onFill("Yes", 3.25, 2.25, "FFFFFF"),
  ]);
  await save(file, `arrow from ${at(file, "wet the felt")} to ${at(file, "roll the mat")}: No`);
  const words = await boxOf(file, "No");
  expect((words.y + words.b) / 2).toBeCloseTo(2.4, 1);
  expect((words.x + words.r) / 2).toBeCloseTo(6.9, 1);
  expect(xmlOf(file, "No")).toMatch(/<a:solidFill><a:srgbClr val="FFFFFF"\/><\/a:solidFill>/u);
});

it("makes a short label's box as wide as it is beside a long one's", async () => {
  const file = await four();
  const [b, c, d] = [at(file, "wet the felt"), at(file, "roll the mat"), at(file, "dry it flat")];
  await save(file, `arrow from ${b} to ${c}: if the frost holds to May`);
  await save(file, `arrow from ${b} to ${d}: No`);
  const words = await boxOf(file, "No");
  expect(words.r - words.x).toBeLessThan(0.7);
});

it("keeps them on the slide where their arrow runs by its edge", async () => {
  const file = await chartOpened([step("card the wool", 0.5, 2), step("wet the felt", 0.5, 2.95), step("roll the mat", 0.5, 3.9)]);
  await save(file, `arrow from ${at(file, "roll the mat")} left to ${at(file, "card the wool")} left · elbow: if it is still wet`);
  const words = await boxOf(file, "if it is still wet");
  expect(words.x).toBeGreaterThanOrEqual(0);
  expect(words.b).toBeLessThanOrEqual(7.5);
});
