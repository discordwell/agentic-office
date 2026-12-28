// What a program gets of a deck it has as bytes: each slide's lines with their names, the ids other programs know, a
// table's cells and a chart's figures as data, and the facts of the deck.
import { box } from "@agentic-office/bench/generator/pptx";
import { expect, test } from "vitest";
import { read, type DeckLine, type DeckReading, type ReadOptions } from "../index.ts";
import { content, deckOf, harbour, textBox, title } from "../testing/deck.ts";

async function reading(file: Uint8Array, options: ReadOptions = {}): Promise<DeckReading> {
  const r = await read(file, options);
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  if (r.format !== "deck") throw new Error(`read as a ${r.format}`);
  return r;
}
const texts = (lines: readonly DeckLine[]): string[] => lines.map((l) => l.text);

test("a slide's lines are its own, its boxes, their paragraphs and its notes, in the folder's notation without anchors", async () => {
  const { lines } = await reading(harbour(), { slide: 1 });
  expect(texts(lines)).toEqual([
    '# slide · layout "Title and Content" · section "Plan"',
    expect.stringMatching(/^title · x [\d.]+ y [\d.]+ w [\d.]+ h [\d.]+: What changes$/u),
    expect.stringMatching(/^content · x [\d.]+ y [\d.]+ w [\d.]+ h [\d.]+$/u),
    "• Fees rise by 3%",
    "  ◦ For boats over 8 m",
    "• Winter **storage** stays free",
    "notes:",
    "Say why the fees rise.",
    "Thank the crew.",
  ]);
  const [slide, , body, fees] = lines;
  expect(lines.map((l) => l.kind)).toEqual(["slide", "box", "box", "paragraph", "paragraph", "paragraph", "notes", "paragraph", "paragraph"]);
  expect(lines.map((l) => l.part).filter((p) => p === "notes")).toHaveLength(3);
  expect(fees).toMatchObject({ under: body?.line, shape: body?.shape, slide: 1, slideId: slide?.slideId, box: null });
  expect(slide).toMatchObject({ shape: null, under: null });
});

test("a table's rows have their cells, a chart every figure, and a box its place in points", async () => {
  const { lines } = await reading(harbour());
  const rows = lines.filter((l) => l.kind === "row");
  expect(texts(rows)).toEqual(["| Boat | 2026 | 2027 |", "| Gig | 120 | 124 |", "| Yawl | 180 | 185 |"]);
  expect(rows[1]?.cells?.map((c) => c.text)).toEqual(["Gig", "120", "124"]);
  const chart = lines.find((l) => l.chart !== undefined);
  expect(chart?.chart).toEqual({
    type: "clustered column",
    title: "Boats a quarter",
    categories: ["Q1", "Q2", "Q3"],
    series: [{ name: "Boats", values: [12, 30, 44] }, { name: "Guests", values: [40, 85, 120] }],
    readOnly: null,
  });
  expect(chart?.box).toEqual([72, 144, 360, 288]);
  expect(texts(lines.filter((l) => l.under === chart?.line))).toContain('series "Boats": 12 · 30 · 44 · colour accent1');
  expect(texts(lines.filter((l) => l.kind === "alt"))).toContain("alt: Boats at the quay");
});

test("no line says how its words fit, what they are drawn on or what the deck's other boxes do", async () => {
  const long = "A berth is held for the season and is let to others while its boat is away for longer than a week. ".repeat(12);
  const slide = { layout: "Title Only", pieces: [title("Berths"), textBox("Long", 3, long), textBox("Red", 3.2, "Over it", { color: { rgb: "C00000" }, size: 11 })] } as const;
  const [alone, beside] = [deckOf([slide]), deckOf([slide, { layout: "Title Only", pieces: [title("More"), ...[1, 2, 3, 4].map((k) => textBox(`Red ${k}`, k, "Red", { color: { rgb: "C00000" } }))] }])];
  const [one, two] = [texts((await reading(alone)).lines), texts((await reading(beside, { slide: 1 })).lines)];
  expect(one).toEqual(two);
  expect(one.join("\n")).not.toMatch(/⚑|fits|overflow|drawn|usual|under its/u);
  expect(one).toContain("text box · x 1.00 y 3.20 w 7.00 h 0.60 · text 11 pt · words C00000: Over it");
});

test("each line has a name of its own, the same at every read", async () => {
  const file = harbour();
  const names = (r: DeckReading): string[] => r.lines.map((l) => l.line);
  const [a, b] = [names(await reading(file)), names(await reading(file))];
  expect(a).toEqual(b);
  expect(new Set(a).size).toBe(a.length);
});

test("part, slide and find leave out the other lines", async () => {
  const file = harbour();
  expect(texts((await reading(file, { part: "notes", slide: 1 })).lines)).toEqual(["notes:", "Say why the fees rise.", "Thank the crew."]);
  expect(texts((await reading(file, { find: "winter storage" })).lines)).toEqual(["• Winter **storage** stays free"]);
});

test("the facts name the slides, layouts, sections, theme and movements", async () => {
  const { facts, lines } = await reading(harbour());
  expect(facts).toMatchObject({ size: { width: 960, height: 540 }, title: "Harbour plan", signed: false });
  expect(facts.slides.map(({ slide, title: words, section, hidden, transition }) => [slide, words, section, hidden, transition])).toEqual([
    [1, "What changes", "Plan", false, null],
    [2, "Fees by boat", "Plan", true, null],
    [3, "Visitors", "Counts", false, "fade"],
  ]);
  expect(facts.slides.map((s) => s.line)).toEqual(lines.filter((l) => l.kind === "slide").map((l) => l.line));
  expect(facts.layouts).toContainEqual({ name: "Title and Content", places: ["title", "content"], slides: 1 });
  expect(facts.themes[0]).toMatchObject({ name: "Harbour", headingFont: "Calibri Light", bodyFont: "Calibri" });
  expect(facts.themes[0]?.colours).toMatchObject({ dk1: "1B1F2A", accent2: "C55A11" });
  expect(facts.sections).toEqual([{ name: "Plan", from: 1, to: 2 }, { name: "Counts", from: 3, to: 3 }]);
});

test("a group's boxes stand under it", async () => {
  const member = (name: string, x: number): ReturnType<typeof textBox> => ({ ...textBox(name, 2, name), kind: "shape", box: box(x, 2, 2, 1) });
  const file = deckOf([{ layout: "Title Only", pieces: [title("Crews"), { kind: "group", name: "Two", box: box(1, 2, 5, 1), children: [member("North", 1), member("South", 4)] }] }]);
  const { lines } = await reading(file);
  const group = lines.find((l) => l.text.startsWith("group"));
  expect(lines.filter((l) => l.under === group?.line && l.kind === "box").map((l) => l.text.split(": ")[1])).toEqual(["North", "South"]);
});
