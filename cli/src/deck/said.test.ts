// What a save, a look and a close say of a deck beside what they write: words of the deck that it was made from, words that
// went without being asked for, figures finer than the deck's, arrows that go astray, and slides left empty.
import { expect, test } from "vitest";
import { box, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { bytesOf, content, deckOf, harbour, partsOf, textBox, title, withPart } from "@agentic-office/calls/testing/deck";
import { deckFolder, type DeckFolder, type SavedFolder } from "@agentic-office/calls/testing/deck-folder";
import type { WordSection } from "@agentic-office/service/ao";
import { isAnother } from "./another-deck.ts";
import { arrowFaults, leftLoose, throughOnce, withJoins } from "./arrow-faults.ts";
import { deckSaid, type DeckSaid } from "./deck-said.ts";
import { deckOf as modelOf, emptiedSlides } from "./emptied.ts";
import { chartFitLines } from "./chart-fit.ts";
import { crowdedFeet } from "./footer-gap.ts";
import { leftBetween } from "./left-of-old.ts";
import { lostIn } from "./lost.ts";
import { finerFigures } from "./rounding.ts";
import { slidesAsOpened, slidesShow } from "./slide-shows.ts";
import { unstood } from "./source-sections.ts";
import { withTaller } from "./taller.ts";

type Lines = (lines: string[]) => string[];
const at = (words: string, to: (line: string) => string | readonly string[]): Lines => (ls) => ls.flatMap((l) => (l.includes(words) ? to(l) : [l]));
const said = (file: Uint8Array): DeckSaid => {
  const s = deckSaid(file);
  if (s === null) throw new Error("no deck");
  return s;
};
const slide = (name: string, lines: readonly string[], ...more: readonly GPiece[]): GSlide => ({ layout: "Title and Content", pieces: [title(name), content(lines), ...more], notes: [`Say ${lines[0] ?? ""}`] });
const picture = (alt: string): GPiece => ({ kind: "picture", name: "Quay", alt, box: box(9, 5, 2, 1), media: 0 });
const table = (rows: readonly (readonly string[])[]): GPiece => ({ kind: "table", name: "Fees", box: box(1, 5, 6, 1), rows });

const LOG = table([["Boat", "Lost days", "Fares lost"], ["Pelican", "41", "£12,300"], ["Heron", "17", "£4,150"], ["Curlew", "23", "£6,820"]]);
const MEDIA = { media: [{ w: 40, h: 20, bands: ["C55A11"] }] };
const FERRIES = deckOf(
  [
    slide("Pelican ferries in 2024", ["Crossings fell by 14% to 23,400 a year", "Skipper Marlow Finch leaves in May"], picture("The Bolsover pier at dusk")),
    slide("Fog on the Bolsover crossing", ["The Foghorn log counts 41 lost days", "Call harbour@ferries.example for the log"], LOG),
    slide("Next steps for the ferries", ["Marlow Finch hands over by 14 May 2024", "Two more radars cost £18,300"]),
    slide("Questions on the ferries", ["Ask Marlow Finch at 01632 960 158"]),
  ],
  MEDIA,
);
const ORCHARD = [
  slide("Orchard walks this autumn", ["Walkers may book a guide for £6", "Paths stay open until 31 October 2027"]),
  slide("Apples ripen early this year", ["We pick 380 crates in September", "Crews start at seven and end at noon"]),
  slide("Cider pressing in the long barn", ["Two presses give 900 litres a day", "Bottles go on sale in the village shop"]),
];

test("a deck about something else is told each thing it still has of the deck it was made from, with its line", async () => {
  const old = said(FERRIES);
  const left = async (file: Uint8Array): Promise<string[]> => { const now = said(file); expect(isAnother(old, now)).toBe(true); return leftBetween(old, now, (await deckFolder(file)).layout.base, { text: "" }).map((f) => f.at); };
  expect(await left(deckOf(ORCHARD).slice())).toEqual([expect.stringContaining("Harbour plan")]);
  const file = withPart(deckOf([
    { ...(ORCHARD[0] as GSlide), pieces: [...(ORCHARD[0]?.pieces ?? []), textBox("Who", 6.6, "Call harbour@ferries.example for the log"), picture("The Bolsover pier at dusk")] },
    { ...(ORCHARD[1] as GSlide), pieces: [...(ORCHARD[1]?.pieces ?? []), LOG] },
    ORCHARD[2] as GSlide,
    slide("Next steps for the ferries", ["Marlow Finch hands over by 14 May 2024", "Two more radars cost £18,300"]),
  ], MEDIA), "/docProps/core.xml", (xml) => xml.replace("Harbour plan", "Orchard walks"));
  const all = (await left(file)).join("\n");
  // The line, the cells as one, the slide as one, and the picture under its old description.
  expect([["harbour@ferries.example", "The Bolsover pier", "slide 4", "the table's "].filter((w) => !all.includes(w)), ["hands over", "£18,300", "Orchard", "Pelican"].filter((w) => all.includes(w))]).toEqual([[], []]);
  // What the session was given beside the deck is of this one.
  expect(leftBetween(old, said(file), (await deckFolder(file)).layout.base, { text: " Call harbour ferries example for the log Call harbour@ferries example for the log " }).map((f) => f.at).join("\n")).not.toContain("harbour@");
});

test("the same deck with new figures, with half its slides gone, or a small one is no deck about something else", () => {
  const old = said(FERRIES);
  const months = deckOf([slide("Pelican ferries in 2025", ["Crossings fell by 9% to 21,300 a year", "Skipper Marlow Finch stays"]), slide("Fog on the Bolsover crossing", ["The Foghorn log counts 38 lost days", "Call harbour@ferries.example for the log"]), slide("Next steps for the ferries", ["Marlow Finch reports by 12 May 2025", "One more radar costs £9,300"])]);
  expect([isAnother(old, said(months)), isAnother(old, said(deckOf(ORCHARD.slice(0, 2)))), isAnother(old, said(deckOf(ORCHARD)))]).toEqual([false, false, true]);
});

const FOLDER = await deckFolder(harbour());
/** What a save says went, of the lines that the folder's files still hold. */
const lost = (before: DeckFolder, mine: Readonly<Record<string, string>>, after: DeckFolder): string[] => lostIn(before.layout.base, new Map(Object.entries({ ...before.layout.base.files, ...mine })), after.layout.base);
test("words that are out of the file though the folder still asks for them are named by their line, and those taken out are not", async () => {
  const gone = await FOLDER.saved({ 1: at("Fees rise", () => []) });
  const file = FOLDER.slides[0] ?? "";
  expect(lost(FOLDER, {}, gone)).toEqual([expect.stringMatching(new RegExp(`${file} line \\d+: .*Fees rise by 3%`, "u"))]);
  expect(lost(FOLDER, { [file]: gone.lines(1).join("\n") }, gone)).toEqual([]);
  expect(lost(FOLDER, {}, await FOLDER.saved({ 1: at("Fees rise", (l) => l.replace("Fees", "**Fees**")) }))).toEqual([]);
});

test("a figure written finer than the one it replaces, or than the deck writes its measure, is named, and one in the deck's form is not", () => {
  const before = { "slides/01.md": "{a} title: Boats up 14%\n{b} content:\n  {c} Costs of £1.2m\n  {d} Rates of 12% and 9%", "slides/02.md": '{e} chart, line\n  series "Gigs": 12% · 9%' };
  const finer = (at: string, text: string): string[] => finerFigures([{ at, text }], before);
  expect(finer("slides/01.md", before["slides/01.md"].replace("14%", "14.2%"))).toEqual([expect.stringMatching(/"14\.2%" replaces "14%"/u)]);
  expect(finer("slides/01.md", `${before["slides/01.md"]}\n  {f} And 7.5% more`)).toEqual([expect.stringMatching(/"7\.5%" has 1 decimal place/u)]);
  expect(finer("slides/02.md", before["slides/02.md"].replace("9%", "9.25%"))).toHaveLength(1);
  expect(finer("slides/01.md", before["slides/01.md"].replace("14%", "15%").replace("£1.2m", "£1.4m"))).toEqual([]);
});

const step = (name: string, x: number, y = 2): GPiece => ({ kind: "shape", name, geom: "rect", box: box(x, y, 2, 1), fill: { rgb: "DDEBF7" }, body: { paras: [{ runs: [{ text: name, size: 16 }] }] } });
const joined = (from: string, to: string, where: readonly [number, number, number, number], more: { readonly sites?: readonly [number, number] } = {}): GPiece => ({ kind: "connector", name: `${from}-${to}`, box: box(...where), from, to, ...more });
const flow = async (...pieces: readonly GPiece[]): Promise<DeckFolder> => deckFolder(deckOf([{ layout: "Title Only", pieces: [title("Steps"), ...pieces] }]));
test("an arrow through a box, one that slants by a hair and one aslant among straight ones are named, each once", async () => {
  const faults = (d: DeckFolder): string[] => throughOnce(arrowFaults(d.lines(1).join("\n"))).map((f) => f.text);
  const straight = [joined("Ask", "Pay", [3, 2.5, 1, 0]), joined("Pay", "Sail", [6, 2.5, 1, 0]), joined("Sail", "Rest", [9, 2.5, 1, 0])];
  const row = [step("Ask", 1), step("Pay", 4), step("Sail", 7), step("Rest", 10)];
  expect(faults(await flow(...row, ...straight))).toEqual([]);
  expect(faults(await flow(...row, ...straight, joined("Ask", "Rest", [3, 2.5, 7, 0])))).toEqual([expect.stringMatching(/^it runs through \{\w+\} and \{\w+\}: /u)]);
  expect(faults(await flow(step("Ask", 1), step("Pay", 4, 2.05), step("Sail", 7), joined("Ask", "Pay", [3, 2.5, 1, 0.05])))).toEqual([expect.stringMatching(/slants by 0\.05 in.*write `y 2\.00`|write `y 2\.05`/u)]);
  expect(faults(await flow(...row, step("Low", 4, 5), ...straight, joined("Ask", "Low", [3, 2.5, 1, 3])))).toEqual([expect.stringContaining("· elbow")]);
});

test("the arrows that a deleted box leaves loose are named with the line that joins its two neighbours", async () => {
  const d = await flow(step("Ask", 1), step("Pay", 5), step("Sail", 9), joined("Ask", "Pay", [3, 2.5, 2, 0]), joined("Pay", "Sail", [7, 2.5, 2, 0]));
  const was = withJoins(null, [d.lines(1).join("\n")]);
  const s = await d.saved({ 1: at(": Pay", () => []) });
  const told = leftLoose(s.lines(1).join("\n"), was).map((f) => f.text).join("\n");
  expect([told.includes(`arrow from ${d.anchor(1, ": Ask")} to ${d.anchor(1, ": Sail")}`) || (told.includes(d.anchor(1, ": Ask")) && told.includes(d.anchor(1, ": Sail"))), leftLoose(d.lines(1).join("\n"), was)]).toEqual([true, []]);
});

test("body text that ends a hair above the footer is named, and text clear of it is not", async () => {
  const foot: GPiece = { kind: "shape", name: "foot", ph: { type: "ftr", idx: 11 }, box: box(1, 6.95, 6, 0.4), body: { paras: [{ runs: [{ text: "Weir and quay", size: 12 }] }] } };
  const on = (y: number): number => { const deck = modelOf(deckOf([{ layout: "Title Only", pieces: [title("Weir"), textBox("Low", y, "Ask at the gate", { size: 18 }), foot] }])); return deck === null ? -1 : crowdedFeet(deck).length; };
  expect([6, 6.2, 6.4, 6.5, 6.55].map(on).filter((n) => n > 0).length).toBeGreaterThan(0);
  expect(on(5)).toBe(0);
});

test("a slide whose content a session took out is named with how full it is, and one that still says as much is not", async () => {
  const full = await deckFolder(deckOf([slide("Fees", Array.from({ length: 9 }, (_, k) => `Boats of ${k + 6} m pay at the gate on the first day of the month`))]));
  const s: SavedFolder = await full.saved({ 1: (ls) => ls.filter((l) => !/Boats of (?:[7-9]|1\d) m/u.test(l)) });
  expect([emptiedSlides(full.file, s.file).map((e) => [e.index, e.share < 1 / 3, e.was > 1 / 3]), emptiedSlides(full.file, full.file)]).toEqual([[[0, true, true]], []]);
});

test("a long part of the document that a deck was made from is named where no slide and no note says anything of it", () => {
  const words = "The gate is oiled each spring and its chain is weighed against the old one before the first boat";
  const section = (heading: string, ...texts: readonly string[]): WordSection => ({ heading, texts, level: 1 }) as unknown as WordSection;
  const sections = [section("Dredging the basin", `The silt barge dredges the basin twice. ${words} leaves in March.`), section("Mooring rings", `Forty iron mooring rings rust beneath the waterline. ${words} comes in April.`), section("Lantern repairs", `Broken lantern glass waits for a glazier. ${words} sails in June.`)];
  const left = unstood(sections, ["Dredging the basin takes two weeks", "Iron mooring rings rust beneath the waterline"]);
  expect([left.of, left.missing.map((s) => s.heading)]).toEqual([3, ["Lantern repairs"]]);
});

test("a slide is drawn anew only where it, or a part it draws, is another than before, wherever it stands now", async () => {
  const s = await FOLDER.saved({ 1: at("Fees rise", (l) => l.replace("3%", "4%")) });
  const [was, now] = [slidesShow(FOLDER.file), slidesShow(s.file)];
  expect([was.map((x, k) => x === now[k]), [...slidesAsOpened(FOLDER.file, s.file)]]).toEqual([[false, true, true], [1, 2]]);
  const moved = await FOLDER.saved({ 2: null });
  expect([[...slidesAsOpened(FOLDER.file, moved.file)], [...partsOf(moved.file).keys()].length > 0, bytesOf(moved.file, "/ppt/presentation.xml").length > 0]).toEqual([[0, 1], true, true]);
});

test("a chart's text that a save makes too large for its place is told with the part it is, and one that was so before is not", async () => {
  const folder = await deckFolder(harbour());
  const sized = (pt: number) => (ls: string[]): string[] => ls.map((l) => l.replace(/^( *text size: ).*/u, `$1category axis ${pt} pt`));
  const told = (from: DeckFolder, s: SavedFolder): string[] => { expect(s.not).toEqual([]); return chartFitLines(from.layout.base, s.layout, s.written); };
  const n = folder.slides.findIndex((_, k) => folder.slide(k + 1).some((l) => l.includes("chart, "))) + 1;
  const large = await folder.saved({ [n]: sized(96) });
  expect(told(folder, large)).toEqual([expect.stringContaining("category axis")]);
  expect(told(large, await large.saved({ [n]: sized(97) }))).toEqual([]);
  expect(told(folder, await folder.saved({ [n]: sized(12) }))).toEqual([]);
});

test("words too many for a box of a row are told the height at which the row holds them, and what is below it the place it then has", async () => {
  const step = (name: string, x: number): GPiece => ({ kind: "shape", name, geom: "rect", box: box(x, 2, 2, 0.8), fill: { rgb: "DDEBF7" }, body: { paras: [{ runs: [{ text: name, size: 14 }] }] } });
  const folder = await deckFolder(deckOf([{ layout: "Title Only", pieces: [title("Steps"), step("Ask", 1), step("Pay", 4), textBox("Low", 3, "Counted at the gate")] }]));
  const s = await folder.saved({ 1: at(": Pay", (l) => `${l} at the gate, then again at the far quay, and once more on the boat before it sails for home`) });
  const fault = s.lines(1).find((l) => l.includes("⚑ overflows"))?.trim() ?? "";
  const ways = withTaller(fault, s.anchor(1, ": Pay").slice(1, -1), s.lines(1).join("\n"), 7.5);
  const facts = [...ways.matchAll(/`([yh] [\d.]+)` for `([yh] [\d.]+)` on lines? ([\d, and]+)/gu)].map((m) => ({ to: m[1] ?? "", from: m[2] ?? "", on: [...(m[3] ?? "").matchAll(/\d+/gu)].map(Number) }));
  expect(facts.map((f) => f.on.length)).toEqual([2, 1]);
  const done = await s.saved({ 1: (ls) => ls.map((l, k) => facts.reduce((x, f) => (f.on.includes(k + 1) ? x.replace(f.from, f.to) : x), l)) });
  expect([done.not, done.flags(1).filter((f) => /overflows|overlapping/u.test(f))]).toEqual([[], []]);
});
