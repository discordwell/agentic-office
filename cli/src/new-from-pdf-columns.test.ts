// ao new <file.docx> --from <file.pdf>: text a PDF sets in columns is read down each column in turn, words of two
// columns never on one line, each paragraph and item whole, and a table stays a table. ao open reads the PDF's pages in
// the same order.
import { readFileSync } from "node:fs";
import { afterAll, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { bodyLines, removeCopies, written } from "./testing/files.ts";
import { flowedPdf, type Box, type FlowText } from "./testing/flowed-pdf.ts";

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
  { head: true, text: "Before the summer comes" },
  { text: "Four people are needed on the first dry morning of the month, and tea is made on the spot. The work is over by noon, so nobody has to stay for the afternoon unless they wish to." },
  { text: "Send word to the lock before the end of the week, so that there are tools for all who come and nobody stands about with empty hands while the others dig." },
];
const ALL = [...LEAD, ...ITEMS, ...CLOSE];

/** Two columns 230 pt wide, 24 pt apart, on Letter paper. */
const [LEFT, RIGHT] = [64, 318];
const TWO = { width: 230, size: 10 };

/** The body's lines, each its words alone: no anchor, look, marker or heading sign. */
const plain = (docx: string): string[] =>
  bodyLines(docx)
    .filter((l) => l !== "" && !l.includes("⟦"))
    .map((l) => l.replace(/^\{\w+\} ?/u, "").replace(/^\[[^\]]*\] ?/u, "").replace(/^(?:#+ |- (?:⟨[^⟩]*⟩ )?)/u, "").replace(/\*\*/gu, ""))
    .filter((l) => l !== "");

async function made(bytes: Uint8Array): Promise<{ docx: string; text: string; lines: string[] }> {
  const pdf = written("poured.pdf", bytes);
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  expect(out.exit, out.text).toBe(0);
  return { docx, text: out.text, lines: plain(docx) };
}

const said = (paras: readonly FlowText[]): string[] => paras.map((p) => p.text);

describe("ao new --from: a page in two columns under a title", () => {
  const boxes: Box[] = [
    { page: 0, x: LEFT, from: 130, to: 330 },
    { page: 0, x: RIGHT, from: 130, to: 400 },
  ];
  const pdf = (): Uint8Array => flowedPdf(ALL, boxes, TWO, [[words(LEFT, 90, TITLE, "B 20")]]);

  it("reads down the first, then the second, each paragraph and item whole", async () => {
    expect((await made(pdf())).lines).toEqual([TITLE, ...said(ALL)]);
  }, MS);

  it("ao open reads the page in that order too", async () => {
    const file = written("poured.pdf", pdf());
    await runAo(["open", file], { PATH: "" });
    const page = readFileSync(`${file}.ao/pages/01.md`, "utf8").replace(/\s+/gu, " ");
    const at = said(ALL).map((t) => page.indexOf(t.split(" ").slice(0, 4).join(" ")));
    expect(at).toEqual([...at].sort((a, b) => a - b));
    expect(at[0]).toBeGreaterThan(-1);
  }, MS);
});

describe("ao new --from: where columns are hard to see", () => {
  it("a gutter no wider than a line is high parts them", async () => {
    const close: Box[] = [
      { page: 0, x: 64, from: 100, to: 300 },
      { page: 0, x: 314, from: 100, to: 400 },
    ];
    expect((await made(flowedPdf(ALL, close, { width: 240, size: 10 }))).lines).toEqual(said(ALL));
  }, MS);

  it("items beside short lines are no table's rows", async () => {
    const narrow: Box[] = [
      { page: 0, x: 90, from: 100, to: 240 },
      { page: 0, x: 240, from: 100, to: 500 },
    ];
    const paras = [...ITEMS, ...LEAD.slice(1)];
    expect((await made(flowedPdf(paras, narrow, { width: 126, size: 10 }))).lines).toEqual(said(paras));
  }, MS);

  it("words drawn out to both edges of a narrow column stay one line", async () => {
    const narrow: Box[] = [
      { page: 0, x: 90, from: 100, to: 420 },
      { page: 0, x: 240, from: 100, to: 700 },
    ];
    expect((await made(flowedPdf(ALL, narrow, { width: 126, size: 11, even: true }))).lines).toEqual(said(ALL));
  }, MS);

  it("a second column that starts higher than the first is read after it", async () => {
    const boxes: Box[] = [
      { page: 0, x: LEFT, from: 124, to: 300 },
      { page: 0, x: RIGHT, from: 100, to: 400 },
    ];
    expect((await made(flowedPdf(ALL, boxes, TWO))).lines).toEqual(said(ALL));
  }, MS);

  it("a first column that goes on under the second keeps its text together", async () => {
    const boxes: Box[] = [
      { page: 0, x: LEFT, from: 100, to: 390 },
      { page: 0, x: RIGHT, from: 100, to: 400 },
    ];
    const paras = [...LEAD, ...ITEMS, ...CLOSE.slice(0, 2)];
    expect((await made(flowedPdf(paras, boxes, TWO))).lines).toEqual(said(paras));
  }, MS);

  it("a last page of a few words takes the columns of the pages before", async () => {
    const boxes: Box[] = [
      { page: 0, x: LEFT, from: 100, to: 196 },
      { page: 0, x: RIGHT, from: 100, to: 196 },
      { page: 1, x: LEFT, from: 100, to: 196 },
      { page: 1, x: RIGHT, from: 100, to: 196 },
      { page: 2, x: LEFT, from: 100, to: 124 },
      { page: 2, x: RIGHT, from: 100, to: 196 },
    ];
    const m = await made(flowedPdf(ALL, boxes, TWO));
    expect(m.lines).toEqual(said(ALL));
  }, MS);
});

describe("ao new --from: words side by side that are no columns", () => {
  it("a table with no rules, cells of some words each, stays a table", async () => {
    const rows = [
      ["Which job of the year", "Who sees to it", "When it is due"],
      ["clear the ditch", "four people", "on a dry day"],
      ["hang the gate", "the smith", "before the frost"],
      ["paint the boat", "anyone who can", "in the last week"],
      ["count the oars", "the keeper", "once a month"],
    ];
    const ops = rows.flatMap((r, k) => r.map((c, j) => words(72 + 160 * j, 120 + 18 * k, c, k === 0 ? "B 10" : "F 10")));
    const m = await made(drawnPdf([[words(72, 80, "The work of the year is shared out as this list shows."), ...ops]]));
    expect(m.lines.filter((l) => l.startsWith("|")).map((l) => l.split("|").slice(1, -1).map((c) => c.replace(/\[[^\]]*\]/u, "").trim()))).toEqual(rows);
  }, MS);
});
