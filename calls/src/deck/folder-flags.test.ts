// The ⚑ lines of a slide's file: what a viewer would see wrong, on the piece it is about, with what clears it; and what is
// no fault, because the deck came with it or its author meant it.
import { expect, test } from "vitest";
import { box, type GPiece, type GRun, type GSlide } from "@agentic-office/bench/generator/pptx";
import { pptxStarter } from "@agentic-office/service/core";
import { content, deckOf, textBox, title, withPart } from "../testing/deck.ts";
import { deckFolder, type DeckFolder } from "../testing/deck-folder.ts";

type Lines = (lines: string[]) => string[];
const at = (words: string | RegExp, to: (line: string) => string | readonly string[]): Lines => (ls) => ls.flatMap((l) => ((typeof words === "string" ? l.includes(words) : words.test(l)) ? to(l) : [l]));
const words = (name: string, [x, y, w, h]: readonly [number, number, number, number], text: string, look: Omit<GRun, "text"> = {}, fill?: string): GPiece => ({ kind: "shape", name, box: box(x, y, w, h), ...(fill === undefined ? { textBox: true } : { geom: "rect", fill: { rgb: fill } }), body: { paras: [{ runs: [{ text, ...look }] }] } });
const LONG = "The boats are counted at the gate each evening and the book is signed by two of the crew. ";
/** One slide of these pieces as this work's own, so that all its faults show. */
const slideOf = (...pieces: readonly GPiece[]): Promise<DeckFolder> => deckFolder(deckOf([{ layout: "Title Only", pieces: [title("Berths"), ...pieces] }], { media: [{ w: 60, h: 20, bands: ["C55A11", "1F4E79"] }] }), { made: true });
const four = (more: (k: number) => readonly GPiece[]): Uint8Array => deckOf(["One", "Two", "Three", "Four"].map((t, k): GSlide => ({ layout: "Title and Content", pieces: [title(t), content(["Pay at the quay", "Ask at the gate"]), ...more(k)] })));

test("each fault that a viewer would see is named on its piece, and is gone once what it asks for is written", async () => {
  const gate = "Ask at the gate";
  const faults: readonly (readonly [string, readonly GPiece[], RegExp, (line: string) => string])[] = [
    ["words over words", [words("A", [1, 2, 6, 0.6], gate), words("B", [1.5, 2.1, 6, 0.6], "Pay at the quay")], /in front of text box .*overlapping/u, (l) => l.replace("y 2.10", "y 3.20")],
    ["under a picture", [words("A", [1, 2, 6, 0.6], gate), { kind: "picture", name: "Pay at", alt: "Pay at the quay", box: box(1, 1.9, 3, 1), media: 0 }], /covering its text/u, (l) => l.replace("y 1.90", "y 3.20")],
    ["past the slide", [words("A", [11, 2, 4, 0.6], "Pay at the quay, or at the gate by the lock")], /past the slide's right edge/u, (l) => l.replace("x 11.00", "x 8.00")],
    ["a word broken", [words("A", [1, 2, 1, 2], "Pay Harbourmasters")], /breaks "Harbourmasters" inside the word/u, (l) => l.replace("w 1.00", "w 2.50")],
    ["faint words", [words("A", [1, 2, 6, 0.6], "Pay at the quay", { color: { rgb: "E8E8E8" } })], /hardly read/u, (l) => l.replace(/words \w+/u, "words tx1")],
    ["dark on dark", [words("A", [1, 2, 6, 0.6], "Pay at the quay", { color: { rgb: "1B1F2A" } }, "1F4E79")], /hard to read.*`words bg1`/u, (l) => l.replace(/words \w+/u, "words bg1")],
  ];
  for (const [name, pieces, fault, mended] of faults) {
    const d = await slideOf(...pieces);
    const s = await d.saved({ 1: (ls) => ls.map((l) => (/\} (?:picture|text box|rectangle) /u.test(l) && (l.includes("Pay") || pieces.length === 1) ? mended(l) : l)) });
    expect([name, d.flags(1).some((f) => fault.test(f)), s.not, s.flags(1).some((f) => fault.test(f))]).toEqual([name, true, [], false]);
  }
});

test("a table's column that breaks a word, and a row filled dark under dark words, are named with the facts that mend them", async () => {
  const narrow = await slideOf({ kind: "table", name: "Crew", box: box(1, 2, 2, 1), rows: [["Harbourmasters", "Boatswains"], ["1", "2"]] });
  const widths = /`(widths [^`]*)`/u.exec(narrow.flags(1).join("\n"))?.[1] ?? "no widths";
  const wide = await narrow.saved({ 1: at("} table", (l) => l.replace(/widths [\d., ]+ in/u, widths).replace("w 2.00", "w 3.40")) });
  expect([wide.not, wide.flags(1).some((f) => f.includes("breaks"))]).toEqual([[], false]);
  const dark = await narrow.saved({ 1: at("} table", (l) => `${l} · cell fills row 2 1F4E79`) });
  const entry = /`(cell text row 2 \w+)`/u.exec(dark.flags(1).join("\n"))?.[1] ?? "no entry";
  const light = await dark.saved({ 1: at("} table", (l) => `${l} · ${entry}`) });
  expect([light.not, light.flags(1).some((f) => f.includes("hard to read"))]).toEqual([[], false]);
});

test("words that a save makes run past their box are named with a size at which they fit", async () => {
  const d = await deckFolder(four(() => []));
  const s = await d.saved({ 2: at("Pay at", (l) => l.replace("Pay at the quay", LONG.repeat(14))) });
  const size = /`(· text \d+ pt)`/u.exec(s.flags(2).join("\n"))?.[1] ?? "no size";
  const fits = await s.saved({ 2: at("} content", (l) => `${l} ${size}`) });
  expect([d.flags(2), fits.not, fits.flags(2).filter((f) => f.includes("overflows")), fits.slide(2).find((l) => l.startsWith("content"))?.includes("fits")]).toEqual([[], [], [], true]);
});

test("a small badge in a corner and shapes of one drawing that lie on each other are no faults", async () => {
  const badge: GPiece = { kind: "shape", name: "Badge", geom: "ellipse", box: box(12.4, 0.2, 0.7, 0.7), fill: { slot: "accent1" } };
  const petal = (x: number, y: number): GPiece => ({ kind: "shape", name: `Petal ${x} ${y}`, geom: "ellipse", box: box(x, y, 2, 2), fill: { slot: "accent2" } });
  const d = await slideOf(badge, petal(4, 2.2), petal(5, 2.2), petal(4.5, 3.2), words("Low", [1, 6.2, 9, 0.6], "Counted at the gate each evening"));
  expect(d.flags(1).filter((f) => /overlapping|empty on its|hard to read/u.test(f))).toEqual([]);
});

test("a deck's own ways are named once in deck.md and on no piece, and a new piece is held to them", async () => {
  const dashes = (y: number, size = 18): GPiece => ({ kind: "shape", name: `Notes ${y}`, textBox: true, box: box(1, y, 6, 1), body: { paras: ["Bundles tied", "Bundles sold"].map((text) => ({ runs: [{ text, size }], bullet: { char: "–" } })) } });
  const plain = (y: number): GPiece => ({ kind: "shape", name: `Line ${y}`, textBox: true, box: box(1, y, 6, 0.9), body: { paras: ["Two went out", "Both came back"].map((text) => ({ runs: [{ text, size: 18 }] })) } });
  const d = await deckFolder(deckOf([1, 2, 3, 4, 5].map((k): GSlide => ({ layout: "Title Only", pieces: [title(`Day ${k}`), plain(2.1), textBox("Foot", 6.2, "Counted at the gate", { size: 18 }), ...(k === 2 || k === 3 ? [dashes(3.6)] : [])] }))));
  const habits = (of: DeckFolder): string[] => of.lines("deck.md").filter((l) => l.startsWith("- ") && l.includes("–"));
  expect([habits(d).length, [1, 2, 3, 4, 5].flatMap((n) => d.flags(n))]).toEqual([1, []]);
  const s = await d.saved({ 1: at("notes", (l) => ["text box · x 7.5 y 2.1 w 5 h 1.6 · words B03A2E: Hired for the week", l]) });
  expect([s.flags(1).some((f) => f.includes("B03A2E")), habits(s)]).toEqual([true, habits(d)]);
});

test("a piece that a save sets apart from the deck's is named, and goes back to its look where that line is deleted", async () => {
  const d = await deckFolder(four(() => []));
  const s = await d.saved({ 2: at("} title", (l) => l.replace("· fits", "· fits · text 20 pt")) });
  expect(s.flags(2)).toEqual([expect.stringMatching(/^⚑ 20 pt .*36 pt/u)]);
  const back = await s.saved({ 2: at("⚑", () => []) });
  expect([back.slide(2), back.flags(2)]).toEqual([d.slide(2), []]);
  // The same size on every title is the deck's.
  const all = await d.saved(Object.fromEntries([1, 2, 3, 4].map((n) => [n, at("} title", (l) => l.replace("· fits", "· fits · text 20 pt"))])));
  expect([1, 2, 3, 4].flatMap((n) => all.flags(n))).toEqual([]);
});

test("a table that grows into the footer is named with a size that keeps it above it, and the footer has nothing", async () => {
  const foot: GPiece = { kind: "shape", name: "foot 9", ph: { type: "ftr", idx: 11 }, box: box(1, 6.9, 8, 0.35), body: { paras: [{ runs: [{ text: "Weir and quay", size: 10 }] }] } };
  const rows = (from: number, n: number): string[] => Array.from({ length: n }, (_, k) => `  | Sluice ${from + k} | Greased |`);
  const d = await (await deckFolder(deckOf([{ layout: "Title Only", pieces: [title("Weir"), foot] }]))).saved({ 1: at("} footer", (l) => ["table · x 1.00 y 1.80 w 9.00 h 4.80", "  | Gate | State |", ...rows(1, 9), l]) });
  const s = await d.saved({ 1: at("Sluice 9", (l) => [l, ...rows(10, 5)]) });
  const size = /`· (text \d+ pt)`/u.exec(s.flags(1).find((f) => f.includes("top of the footer")) ?? "")?.[1] ?? "no size";
  const clear = await s.saved({ 1: at("} table", (l) => `${l.replace(/ · text [\d–]+ pt/u, "")} · ${size}`) });
  expect([clear.not, clear.flags(1).filter((f) => f.includes("foot")), clear.slide(1).find((l) => l.startsWith("footer"))]).toEqual([[], [], d.slide(1).find((l) => l.startsWith("footer"))]);
});

test("a title that parts a figure from its word, a sentence in one figure's place and a label too long for its side are named with what mends them", async () => {
  const start = await deckFolder(pptxStarter());
  const s = await start.saved({
    "slides/11.md": '# slide · layout "Title Only"\ntitle: The harbour takes the crane and all of its new rails by 2 August\n',
    "slides/12.md": '# slide · layout "Big Number"\ntitle: Boats\ncontent: 240 boats berth at the quay in every month of the year and each of them pays\n',
  });
  expect(s.flags(2)).toEqual([expect.stringContaining('breaks "2 August" across lines')]);
  const [, figure = "", sentence = ""] = /write `([^`]*)`, and end the `takeaway ·` line with `([^`]*)`/u.exec(s.flags(3).join("\n")) ?? [];
  const mended = await s.saved({ 2: at("2 August", (l) => l.replace("2 August", "2⍽August")), 3: (ls) => ls.map((l) => (l.includes("240 boats") ? l.replace(/240 boats.*$/u, figure) : l.includes("} takeaway") ? `${l.replace(/: $/u, "")}${sentence}` : l)) });
  expect([figure, mended.not, mended.flags(2), mended.flags(3)]).toEqual(["240", [], [], []]);
  const upright = withPart(deckOf([{ layout: "Title Only", pieces: [title("Berths"), words("Side", [1, 2, 0.5, 2.6], "Boats at the quay")] }]), "/ppt/slides/slide1.xml", (x) => x.replace(/(Side[\s\S]*?<a:bodyPr)/u, '$1 vert="vert270"'));
  const label = await (await deckFolder(upright)).saved({ 1: at("Boats at", (l) => l.replace("h 2.60", "h 0.90")) });
  const high = /`(h [\d.]+)` gives it room/u.exec(label.flags(1).join("\n"))?.[1] ?? "no height";
  expect((await label.saved({ 1: at("Boats at", (l) => l.replace("h 0.90", high)) })).flags(1).filter((f) => f.includes("upright"))).toEqual([]);
});

test("words over what the master draws, and near the slide's edge, say so on their line with where their ink lies", async () => {
  const band = '<p:sp><p:nvSpPr><p:cNvPr id="90" name="Band"/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="6217920"/><a:ext cx="6400800" cy="320040"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFC000"/></a:solidFill></p:spPr></p:sp>';
  const d = await deckFolder(withPart(deckOf([{ layout: "Title Only", pieces: [title("Berths"), words("On", [1, 6.7, 6, 0.4], "Pay at the quay"), words("Low", [8, 7.05, 4, 0.4], "Ask at the gate")] }]), "/ppt/slideMasters/slideMaster1.xml", (x) => x.replace("</p:grpSpPr>", `</p:grpSpPr>${band}`)));
  const line = (words: string): string => d.slide(1).find((l) => l.includes(words)) ?? "";
  expect(line("Pay at")).toMatch(/words over the master's shape, where the inks meet at x [\d.]+ y [\d.]+ w [\d.]+ h [\d.]+, up [\d.]+ in clears it/u);
  expect([/([\d.]+) in from the bottom edge/u.exec(line("Ask at"))?.[1], line("Ask at").includes("words over")]).toEqual(["0.10", false]);
});
