// ao check names a box put on a slide that is unlike those it stands among: no arrow to it in a chart of joined boxes,
// other corners in a row of like ones, one of a new slide drawn otherwise than the deck's other slides draw it, one
// filled on a picture whose words had no box, and words that lost their look.
import { afterEach, expect, it } from "vitest";
import { box, type GColor, type GPiece, type GRun, type GSlide } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { joined, step } from "./testing/flow-chart.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

/** What ao check says of `now` against `old`, a line a finding. */
async function said(now: Uint8Array, old: Uint8Array): Promise<string[]> {
  const { text } = await runAo(["check", written("Kilns.pptx", now), "--against", written("Kilns, as it was.pptx", old)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const all = (now: readonly GSlide[], old: readonly GSlide[]): Promise<string[]> => said(smallDeck("Kilns", now), smallDeck("Kilns", old));
/** Those of its boxes. */
const findings = async (now: readonly GSlide[], old: readonly GSlide[]): Promise<string[]> => (await all(now, old)).filter((l) => /\bbox/u.test(l));
const slide = (title: string, ...pieces: GPiece[]): GSlide => ({ layout: "Title Only", pieces: [titleOf(title), ...pieces] });

const CHART = [step("Throw", 1, 3), step("Dry", 4, 3), step("Fire", 7, 3), joined("Throw", "Dry", [2.6, 3.4, 1.4, 0]), joined("Dry", "Fire", [5.6, 3.4, 1.4, 0])];

it("names a new box of a flow chart that no arrow joins, and not one an arrow leads to", async () => {
  const old = [slide("From clay to pot", ...CHART)];
  expect(await findings([slide("From clay to pot", ...CHART, step("Glaze", 10, 3))], old)).toEqual([
    '- slide 1 "From clay to pot": the new box "Glaze" has no arrow to or from it, where arrows join every other box. Draw the arrows that lead to it and on.',
  ]);
  expect(await findings([slide("From clay to pot", ...CHART, step("Glaze", 10, 3), joined("Fire", "Glaze", [8.6, 3.4, 1.4, 0]))], old)).toEqual([]);
  const wide = (w: number): GPiece => ({ ...step("Glaze", 10, 3), box: box(10, 3, w, 0.8) });
  expect(await findings([slide("From clay to pot", ...CHART, wide(2))], old)).toEqual([expect.stringContaining('the new box "Glaze" has no arrow')]);
  expect(await findings([slide("From clay to pot", ...CHART, wide(3.2))], old)).toEqual([]);
});

it("says nothing of words alone under the boxes that arrows join", async () => {
  const drawn = CHART.map((p) => (p.kind === "shape" ? { ...p, geom: "rect", fill: { rgb: "E7E6E6" } } : p) as GPiece);
  const old = [slide("From clay to pot", ...drawn)];
  const under = { ...step("Ines Ode", 1, 4, "rect") };
  expect(await findings([slide("From clay to pot", ...drawn, under)], old)).toEqual([]);
  expect(await findings([slide("From clay to pot", ...drawn, { ...under, fill: { rgb: "E7E6E6" } } as GPiece)], old)).toEqual([expect.stringContaining('the new box "Ines Ode" has no arrow')]);
});

it("names a new box with square corners in a row of round ones, and not one like them", async () => {
  const row = [step("Raku", 1, 3), step("Salt", 4, 3), step("Slip", 7, 3)];
  const old = [slide("What we fire", ...row)];
  expect(await findings([slide("What we fire", ...row, step("Celadon", 10, 3, "rect"))], old)).toEqual([
    '- slide 1 "What we fire": the new box "Celadon" has square corners, where theirs are round: "Raku", "Salt" and "Slip". Make it from a copy of one of them.',
  ]);
  expect(await findings([slide("What we fire", ...row, step("Celadon", 10, 3))], old)).toEqual([]);
});

it("names a new box with neither fill nor frame in a row of filled ones, and not one that is framed instead", async () => {
  const tile = (words: string, x: number, look: Partial<GPiece>): GPiece => ({ ...step(words, x, 3, "rect"), ...look }) as GPiece;
  const row = [tile("Raku", 1, { fill: { rgb: "E7E6E6" } }), tile("Salt", 4, { fill: { rgb: "E7E6E6" } }), tile("Slip", 7, { fill: { rgb: "E7E6E6" } })];
  const old = [slide("What we fire", ...row)];
  expect(await findings([slide("What we fire", ...row, tile("Celadon", 10, { line: { rgb: "1F4E79" } }))], old)).toEqual([]);
  expect(await findings([slide("What we fire", ...row, tile("Celadon", 10, {}))], old)).toEqual([expect.stringContaining('the new box "Celadon" has no fill, where they have one')]);
});

it("names the boxes of a new slide drawn otherwise than the same ones of the other slides", async () => {
  const parts = (geom: string): GPiece[] => [step("Clay", 1, 0.2, geom), step("Kiln", 3, 0.2, geom)];
  const old = ["Digging it", "Drying it", "Firing it"].map((t) => slide(t, ...parts("roundRect")));
  expect(await findings([...old, slide("Selling it", ...parts("rect"))], old)).toEqual([
    `- slide 4 "Selling it": the boxes "Clay" and "Kiln" have square corners, where the other slides' are round. Copy them from one of those slides.`,
  ]);
  expect(await findings([...old, slide("Selling it", ...parts("roundRect"))], old)).toEqual([]);
});

it("names new slides whose boxes are drawn otherwise alike in one line, with their outline and where their words begin", async () => {
  const tab = (words: string, x: number, geom: string, look: { line?: GColor; align: "l" | "ctr" }): GPiece => {
    const { align, ...drawn } = look;
    return { kind: "shape", name: words, geom, box: box(x, 0.2, 1.6, 0.4), fill: { rgb: "FFFFFF" }, ...drawn, body: { paras: [{ runs: [{ text: words, size: 12 }], align }] } };
  };
  const tabs = (geom: string, look: { line?: GColor; align: "l" | "ctr" }): GPiece[] => [tab("Clay", 1, geom, look), tab("Kiln", 3, geom, look)];
  const old = ["Digging it", "Drying it", "Firing it"].map((t) => slide(t, ...tabs("roundRect", { line: { rgb: "7F7F7F" }, align: "ctr" })));
  const fresh = ["Selling it", "Sending it"].map((t) => slide(t, ...tabs("rect", { align: "l" })));
  expect(await findings([...old, ...fresh], old)).toEqual([
    `- slides 4 and 5: the boxes "Clay" and "Kiln" have square corners, no outline and words at the left, where the other slides' are round, with an outline and words in the middle. Copy them from one of those slides.`,
  ]);
});

it.each<[string, Partial<GPiece>, Partial<GPiece>]>([
  ["filled and with no frame", { line: { rgb: "7F7F7F" } }, { fill: { rgb: "1F4E79" } }],
  ["framed and with no fill", { fill: { rgb: "E7E6E6" } }, { line: { rgb: "7F7F7F" } }],
  ["square in a row of round ones", { geom: "roundRect", fill: { rgb: "E7E6E6" } }, { geom: "rect", fill: { rgb: "1F4E79" } }],
])("says nothing of a new chapter's own tile on its slides, %s, as each chapter's is on its own", async (_, plain, own) => {
  const tiles = (chapters: readonly string[], at: string): GPiece[] =>
    chapters.map((words, k) => ({ kind: "shape", name: words, geom: "rect", box: box(1 + 2 * k, 0.2, 1 + 0.1 * words.length, 0.4), ...(words === at ? own : plain), body: { paras: [{ runs: [{ text: words, size: 12 }] }] } }) as GPiece);
  const deck = (...chapters: readonly string[]): GSlide[] => chapters.flatMap((at) => ["first", "then"].map((when) => slide(`${at}, ${when}`, ...tiles(chapters, at))));
  const [old, now] = [deck("Clay", "Kiln", "Shop"), deck("Clay", "Kiln", "Shop", "Visitors")];
  expect(await findings(now, old)).toEqual([]);
  // The same tile unlike the others where no slide marks its own so.
  const unmarked = (chapters: readonly string[]): GSlide[] => ["Digging it", "Drying it", "Firing it"].map((t) => slide(t, ...tiles(chapters, "")));
  expect(await findings([...unmarked(["Clay", "Kiln", "Shop"]), slide("Selling it", ...tiles(["Clay", "Kiln", "Shop"], "Shop"))], unmarked(["Clay", "Kiln", "Shop"]))).toEqual([expect.stringMatching(/the box "Shop" has .*, where the other slides' /u)]);
});

it("names words that lost their look when they were written anew, and says nothing of a deck restyled", async () => {
  const note = (words: string, look: Omit<GRun, "text"> = {}): GSlide => slide("What we fire", boxOf("Note", 5, words, look), boxOf("Hours", 6, "Open on Fridays", { size: 20 }));
  const own = { size: 28, bold: true };
  expect(await all([note("Forty pots a week")], [note("Thirty pots a week", own)])).toEqual([
    '- slide 1 "What we fire": "Forty pots a week" shows in Calibri 18 in #1B1F2A, where the words before it showed in Calibri 28 bold in #1B1F2A. Give it that look: write new words into the run that is there, not over the whole text.',
  ]);
  expect(await all([note("Forty pots a week", own)], [note("Thirty pots a week", own)])).toEqual([]);
  const restyled = (look: Omit<GRun, "text">): GSlide => slide("What we fire", boxOf("Note", 3, "Open on Mondays", look), boxOf("Hours", 5, "Shut on Fridays", look));
  expect(await all([restyled({}), note("Forty pots a week")], [restyled(own), note("Thirty pots a week", own)])).toEqual([]);
});

it("says nothing of a state in a table that looks as the same one did in its other rows", async () => {
  const jobs = (state: string): Uint8Array =>
    smallDeck("Kilns", [slide("What is left to do", { kind: "table", name: "Jobs", box: box(1, 2, 8, 2), rows: [["Job", "State"], ["Mend the door", "Done"], ["Sweep the flue", state]] })]);
  const old = partsRewritten(jobs("Open"), (d) => d.slides.map((s) => s.part), (x) => x.replace('<a:rPr lang="en-US" dirty="0"/><a:t>Open<', '<a:rPr lang="en-US" b="1"/><a:t>Open<'));
  expect(await said(jobs("Done"), old)).toEqual([]);
  expect(await said(jobs("Begun"), old)).toEqual([expect.stringContaining('"Begun" shows in')]);
});

it("says nothing of the typeface of words that are in another script now, which has one of its own", async () => {
  const note = (words: string, look: Omit<GRun, "text"> = {}): GSlide => slide("What we fire", boxOf("Note", 5, words, look), boxOf("Hours", 6, "Open on Fridays", { size: 20 }));
  const own = { font: "Georgia" };
  expect(await all([note("Forty pots a week")], [note("Thirty pots a week", own)])).toEqual([expect.stringContaining('"Forty pots a week" shows in Calibri 18 in #1B1F2A, where the words before it showed in Georgia 18 in #1B1F2A.')]);
  expect(await all([note("週に四十個の壺")], [note("Thirty pots a week", own)])).toEqual([]);
});

it("names new words that kept the size of those before them and lost their bold, and not a deck whose words gave it up", async () => {
  const labels = (heavy: Omit<GRun, "text">, ...words: readonly string[]): GSlide => slide("What we fire", ...words.map((w, k) => boxOf(`Label ${k}`, 3 + k, w, { size: 16, ...heavy })));
  const old = [labels({ bold: true }, "Clay, by the pit", "Kiln, in the yard")];
  expect(await all([labels({}, "Our clay", "Our kiln")], old)).toEqual([
    '- slide 1 "What we fire": "Our clay" and "Our kiln" show in Calibri 16 in #1B1F2A, where the words before them showed in Calibri 16 bold in #1B1F2A. Give them that look: write new words into the run that is there, not over the whole text.',
  ]);
  expect(await all([labels({ bold: true }, "Our clay", "Our kiln")], old)).toEqual([]);
  expect(await all([labels({}, "Clay, by the pit", "Kiln, in the yard")], old)).toEqual([]);
});

it("says nothing of a label's look where the words it stood for are back, marked in a colour of its own or in a box of another fill", async () => {
  const [white, black] = [{ bold: true, color: { rgb: "FFFFFF" } } as const, { rgb: "000000" } as const];
  const note = (words: string, look: Omit<GRun, "text"> = {}, fill?: GColor): GSlide => slide("What we fire", { ...boxOf("Note", 4, words, look), ...(fill === undefined ? {} : { fill }) } as GPiece);
  const marked = partsRewritten(smallDeck("Kilns", [note("Withheld", white)]), (d) => d.slides.map((s) => s.part), (x) => x.replace(/(<a:srgbClr val="FFFFFF"\/><\/a:solidFill>)(?=<\/a:rPr><a:t>Withheld)/u, '$1<a:highlight><a:srgbClr val="000000"/></a:highlight>'));
  const back = smallDeck("Kilns", [note("Forty pots a week")]);
  expect(await said(back, marked)).toEqual([]);
  expect(await said(back, smallDeck("Kilns", [note("Withheld", white, black)]))).toEqual([]);
  expect(await said(back, smallDeck("Kilns", [note("Thirty pots a week", white)]))).toEqual([expect.stringContaining('"Forty pots a week" shows in')]);
});

it("names words put on a picture in a filled box where the others stand on the picture itself", async () => {
  const deck = (...pieces: GPiece[]): Uint8Array =>
    smallDeck("Kilns", [slide("What we fire", { kind: "picture", name: "Kiln", alt: "The kiln at dusk", box: box(1, 2, 8, 4), media: 0 }, boxOf("Said", 2.4, "Fired at dusk"), ...pieces)], [{ w: 60, h: 40, bands: ["7FA3B5"] }]);
  const more = boxOf("More", 4, "Cooled by morning");
  expect(await said(deck({ ...more, fill: { rgb: "FFFFFF" } } as GPiece), deck())).toEqual([
    '- slide 1 "What we fire": "Cooled by morning" stands in a filled box on the picture, where the words on it stood on the picture itself. Take the fill off, and set the words in a colour that reads on the picture.',
  ]);
  expect(await said(deck(more), deck())).toEqual([]);
  // Words that stood there get a ground to be read on, and a pin has one.
  const filledIn = (p: GPiece): GPiece => ({ ...p, fill: { rgb: "FFFFFF" } }) as GPiece;
  expect(await said(deck(filledIn(more)), deck(more))).toEqual([]);
  expect(await said(deck({ ...filledIn(boxOf("Pin", 4, "3")), geom: "ellipse", box: box(4, 4, 0.5, 0.5) } as GPiece), deck())).toEqual([]);
});
