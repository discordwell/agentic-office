// Text a PDF sets in columns is read down each column in turn, words of two columns never on one line, and each
// paragraph and item whole; a table stays a table. As ao open gives the PDF's pages.
import { readFileSync } from "node:fs";
import { afterAll, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { filesUnder } from "@agentic-office/host/store";
import { removeCopies, written } from "./testing/files.ts";
import { flowedPdf, type Box, type FlowText, type Setting } from "./testing/flowed-pdf.ts";

afterAll(removeCopies);
const MS = 120_000;

const TITLE = "The path by the water";
const LEAD: FlowText[] = [
  { head: true, text: "What was found" },
  { text: "The lower path was under water for nine days in the spring, and the boards by the second gate were carried as far as the mill before anyone could reach them with a rope." },
  { text: "Nobody was hurt, yet the walkers who had asked for a place that week were sent round by the road, which is longer and has no shelter at all from the wind." },
  { text: "The posts on the inside of the bend held well, but two of them lean and will have to be set again before the summer, when the grass is cut and the ground is firm enough." },
];
const ITEMS: FlowText[] = [
  { mark: "1.", text: "gloves that keep the wet out, and a coat you can wash" },
  { mark: "2.", text: "a spade with a clean edge, where you have one" },
  { mark: "3.", text: "something to eat, as the shop by the bridge is shut" },
  { mark: "4.", text: "the key to the shed, if you were the last to lock it" },
];
const CLOSE: FlowText[] = [
  { head: true, text: "In the summer" },
  { text: "Four hands are needed on the first dry morning of the month, and tea is made on the spot. The work is over by noon, so nobody has to stay for the afternoon unless they wish to." },
  { text: "Send word to the lock before the end of the week, so that there are tools for all who come and nobody stands about with empty hands while the others dig." },
];
const ALL = [...LEAD, ...ITEMS, ...CLOSE];

/** Two columns 230 pt wide, 24 pt apart, on Letter paper. */
const [LEFT, RIGHT] = [64, 318];
const TWO = { width: 230, size: 10 };
const box = (page: number, x: number, from: number, to: number): Box => ({ page, x, from, to });

const titled = (): Uint8Array =>
  flowedPdf(ALL, [box(0, LEFT, 130, 330), box(0, RIGHT, 130, 400)], TWO, [[words(LEFT, 90, TITLE, "B 20")]]);

/** Pages with columns hard to see: the paragraphs and what they are poured into. */
const HARD: readonly (readonly [string, readonly FlowText[], readonly Box[], Setting])[] = [
  ["a gutter as wide as a line is high", ALL, [box(0, 72, 100, 295), box(0, 326, 100, 780)], { width: 240, size: 10, even: true }],
  ["a gutter narrower than that", [...ITEMS, ...LEAD.slice(1)], [box(0, 72, 100, 311), box(0, 282, 100, 780)], { width: 200, size: 9 }],
  ["narrow columns close together", ALL, [box(0, 72, 100, 364), box(0, 246, 100, 780)], { width: 160, size: 9, even: true }],
  ["lines of three words drawn out to both edges", ALL, [box(0, 72, 100, 569), box(0, 206, 100, 780)], { width: 110, size: 11, even: true }],
  [
    "a list beside short lines of text",
    [...ITEMS, ...LEAD.slice(1)],
    [box(0, 90, 100, 240), box(0, 240, 100, 500)],
    { width: 126, size: 10 },
  ],
  [
    "words drawn out to both edges of a narrow column",
    ALL,
    [box(0, 90, 100, 420), box(0, 240, 100, 700)],
    { width: 126, size: 11, even: true },
  ],
  ["a second column that starts higher than the first", ALL, [box(0, LEFT, 124, 300), box(0, RIGHT, 100, 400)], TWO],
  ["a first column that goes on far under the second", ALL.slice(0, -1), [box(0, LEFT, 100, 390), box(0, RIGHT, 100, 400)], TWO],
  [
    "a last page of a few words",
    ALL,
    [...[0, 1].flatMap((page) => [box(page, LEFT, 100, 172), box(page, RIGHT, 100, 172)]), box(2, LEFT, 100, 124), box(2, RIGHT, 100, 172)],
    TWO,
  ],
];

/** A table with no rules, each cell of some words. */
const ROWS = [
  ["Which job of the year", "Who sees to it", "When it is due"],
  ["clear the ditch", "four people", "on a dry day"],
  ["hang the gate", "the smith", "before the frost"],
  ["paint the boat", "anyone who can", "in the last week"],
  ["count the oars", "the keeper", "once a month"],
];
const listed = (): Uint8Array =>
  drawnPdf([
    [
      words(72, 80, "The work of the year is shared out as this list shows."),
      ...ROWS.flatMap((r, k) => r.map((c, j) => words(72 + 160 * j, 120 + 18 * k, c, k === 0 ? "B 10" : "F 10"))),
    ],
  ]);

/** The pages' lines as ao open writes them, without their first and a heading's sign. */
async function read(bytes: Uint8Array): Promise<string[]> {
  const pdf = written("poured.pdf", bytes);
  await runAo(["open", pdf], { PATH: "" });
  return filesUnder(`${pdf}.ao`)
    .filter((f) => f.startsWith("pages/"))
    .sort()
    .flatMap((f) => readFileSync(`${pdf}.ao/${f}`, "utf8").split("\n").slice(1))
    .map((l) => l.replace(/^#+ /u, ""))
    .filter((l) => l !== "");
}

const printed = (paras: readonly FlowText[]): string[] => paras.map((p) => (p.mark === undefined ? p.text : `${p.mark} ${p.text}`));

describe("ao open of a PDF: text in columns", () => {
  it("under a title, each paragraph and item whole", async () => {
    expect(await read(titled())).toEqual([TITLE, ...printed(ALL)]);
  }, MS);

  it.each(HARD)("%s", async (_name, paras, boxes, set) => {
    const lines = await read(flowedPdf(paras, boxes, set));
    expect(lines.join(" ")).toBe(printed(paras).join(" "));
    // Only a paragraph the end of a column cuts is in two.
    expect(lines.length).toBeLessThan(paras.length + boxes.length);
  }, MS);

  it("cells side by side are a table's rows", async () => {
    expect((await read(listed())).slice(1).join(" · ")).toBe(ROWS.map((r) => r.join(" | ")).join(" · "));
  }, MS);
});
