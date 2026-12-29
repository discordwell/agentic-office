// Pieces moved, sized and copied: arrows that go with the boxes they join, room made for a new piece, a group and its
// members, cards of a row, pictures in their frames, and a slide's words under another layout.
import { readFileSync } from "node:fs";
import { expect, test } from "vitest";
import { box, pngOf, type GPiece } from "@agentic-office/bench/generator/pptx";
import { jpegMeans } from "@agentic-office/deck/jpeg";
import { bytesOf, content, deckOf, harbour, partsOf, textBox, title, withPart } from "../testing/deck.ts";
import { deckFolder, type DeckFolder } from "../testing/deck-folder.ts";

type At = readonly [x: number, y: number, w: number, h: number];
type Lines = (lines: string[]) => string[];
const at = (words: string | RegExp, to: (line: string) => string | readonly string[]): Lines => (ls) => ls.flatMap((l) => ((typeof words === "string" ? l.includes(words) : words.test(l)) ? to(l) : [l]));
const step = (name: string, where: At): GPiece => ({ kind: "shape", name, geom: "rect", box: box(...where), fill: { rgb: "DDEBF7" }, body: { paras: [{ runs: [{ text: name, size: 16 }] }] } });
const joined = (from: string, to: string, where: At): GPiece => ({ kind: "connector", name: `${from} to ${to}`, box: box(...where), from, to });
const CREW: GPiece = { kind: "group", name: "Crew", box: box(1, 2, 6, 1), children: [step("Ann", [1, 2, 2, 1]), step("Bob", [5, 2, 2, 1]), joined("Ann", "Bob", [3, 2.5, 2, 0])] };
const FOLDER = await deckFolder(
  deckOf([
    { layout: "Title Only", pieces: [title("Steps"), step("Ask", [1, 2, 2, 1]), step("Pay", [5, 2, 2, 1]), step("Sail", [9, 2, 2, 1]), joined("Ask", "Pay", [3, 2.5, 2, 0]), joined("Pay", "Sail", [7, 2.5, 2, 0]), textBox("Low", 6, "Counted at the gate")] },
    { layout: "Title Only", pieces: [title("Crew"), CREW] },
    { layout: "Title and Content", pieces: [title("Words"), content(["One", "Two"])] },
  ]),
);
const xmlOf = (d: DeckFolder, n: number): string => partsOf(d.file).get(`/ppt/slides/slide${n}.xml`) ?? "";
/** The place of a slide's pieces whose line these words are in: x, y, w and h. */
const places = (d: DeckFolder, n: number, words: string | RegExp): number[][] => d.slide(n).filter((l) => (typeof words === "string" ? l.includes(words) : words.test(l))).flatMap((l) => { const m = / x (-?[\d.]+) y (-?[\d.]+) w ([\d.]+) h ([\d.]+)/u.exec(l); return m === null ? [] : [m.slice(1).map(Number)]; });
/** The images that a deck holds. */
const images = (d: DeckFolder): Uint8Array[] => [...partsOf(d.file).keys()].filter((p) => p.startsWith("/ppt/media/")).map((p) => bytesOf(d.file, p));
const glued = (d: DeckFolder, n: number): number => [...xmlOf(d, n).matchAll(/<a:stCxn [^>]*\/><a:endCxn /gu)].length;

test("the arrows of a box that moves go with it, glued as they were, and turn to another box where their line names it", async () => {
  const s = await FOLDER.saved({ 1: at(": Pay", (l) => l.replace("y 2.00", "y 4.00")) });
  expect([places(s, 1, "arrow"), glued(s, 1), s.not]).toEqual([[[3, 2.5, 2, 2], [7, 2.5, 2, 2]], 2, []]);
  const led = await FOLDER.saved({ 1: at(`{${FOLDER.anchor(1, ": Ask").slice(1, -1)}} right`, (l) => l.replace(FOLDER.anchor(1, ": Pay"), FOLDER.anchor(1, ": Sail"))) });
  expect(places(led, 1, "arrow")[0]).toEqual([3, 2.5, 6, 0]);
  // A box that goes leaves its arrows drawn, their ends free, and they are named.
  const gone = await FOLDER.saved({ 1: at(": Pay", () => []) });
  expect([places(gone, 1, "arrow"), glued(gone, 1)]).toEqual([[[3, 2.5, 2, 0], [7, 2.5, 2, 0]], 0]);
});

test("room is made below or right of a place for all that stands there, its arrows with it", async () => {
  const below = await FOLDER.saved({ 1: at("notes", (l) => ["everything below y 5.00 in moves down 0.50 in", l]) });
  expect([places(below, 1, "Counted"), places(below, 1, "rectangle")]).toEqual([[[1, 6.5, 7, 0.6]], places(FOLDER, 1, "rectangle")]);
  const right = await FOLDER.saved({ 1: at("notes", (l) => ["everything right of x 4.00 in moves right 1.00 in", l]) });
  expect([places(right, 1, "rectangle").map(([x]) => x), places(right, 1, "arrow").map(([x, , w]) => [x, w])]).toEqual([[1, 6, 10], [[3, 3], [8, 2]]]);
  const none = await FOLDER.saved({ 1: at("notes", (l) => ["everything below y 7.20 in moves down 0.50 in", l]) });
  expect([none.same(FOLDER), none.not.length]).toEqual([true, 1]);
});

test("a group moves and grows with all that is in it, holds a member that moves, and is copied whole with its arrows joined", async () => {
  const members = (d: DeckFolder, n: number): number[][] => places(d, n, /^ {2}(?:rectangle|arrow)/u);
  const moved = await FOLDER.saved({ 2: at('group "Crew"', (l) => l.replace("y 2.00", "y 4.00")) });
  expect(members(moved, 2)).toEqual([[1, 4, 2, 1], [5, 4, 2, 1], [3, 4.5, 2, 0]]);
  const sized = await FOLDER.saved({ 2: at('group "Crew"', (l) => l.replace("w 6.00 h 1.00", "w 9.00 h 1.50")) });
  expect(members(sized, 2)).toEqual([[1, 2, 3, 1.5], [7, 2, 3, 1.5], [4, 2.75, 3, 0]]);
  const out = await FOLDER.saved({ 2: at(": Bob", (l) => l.replace("x 5.00", "x 6.00")) });
  expect([places(out, 2, "group"), members(out, 2)]).toEqual([[[1, 2, 7, 1]], [[1, 2, 2, 1], [6, 2, 2, 1], [3, 2.5, 3, 0]]]);
  const lines = FOLDER.lines(2);
  const from = lines.findIndex((l) => l.includes("group"));
  const copy = await FOLDER.saved({ 3: at("notes", (l) => [...lines.slice(from, -1).map((x) => x.replace("y 2.", "y 4.").replace(": Bob", ": Cat")), l]) });
  expect([members(copy, 3), copy.slide(3).filter((l) => /: (?:Ann|Cat)$/u.test(l)).length, glued(copy, 3), copy.not]).toEqual([members(moved, 2), 2, 1, []]);
});

test("a card typed among the cards of a row stands there in their look, and the others make room within the row's span", async () => {
  const cards = await FOLDER.saved({ "slides/90.md": '# slide · layout "Title Only"\ntitle: Jobs\npieces · row\n  - heading: Wash\n    text: Jars washed\n  - heading: Fill\n    text: Jars filled\n  - heading: Seal\n    text: Jars sealed\n' });
  const row = (d: DeckFolder): number[][] => places(d, 4, /^ {2}rounded/u);
  const words = (d: DeckFolder): string[] => d.slide(4).filter((l) => l.startsWith("    **")).map((l) => l.trim());
  const span = (d: DeckFolder): number[] => [row(d)[0]?.[0] ?? 0, Number(((row(d).at(-1)?.[0] ?? 0) + (row(d).at(-1)?.[2] ?? 0)).toFixed(1))];
  const more = await cards.saved({ 4: at("Jars washed", (l) => [l, "  rounded rectangle", "    **Rinse**", "    Jars rinsed"]) });
  expect([more.not, words(more), span(more), new Set(row(more).map(([, y, w, h]) => `${y} ${w} ${h}`)).size]).toEqual([[], ["**Wash**", "**Rinse**", "**Fill**", "**Seal**"], span(cards), 1]);
  const first = await cards.saved({ 4: (ls) => { const k = ls.findIndex((l) => /^ {2}\{\w+\} rounded/u.test(l)); return [...ls.slice(0, k), "  rounded rectangle", "    **Rinse**", "    Jars rinsed", ...ls.slice(k)]; } });
  expect([first.not, words(first), span(first)]).toEqual([[], ["**Rinse**", "**Wash**", "**Fill**", "**Seal**"], span(cards)]);
  // Its lines put elsewhere in the row, a card goes there.
  const lines = cards.lines(4);
  const fill = lines.findIndex((l) => l.includes("Fill")) - 1;
  const moved = await cards.saved({ 4: (ls) => { const card = ls.slice(fill, fill + 3); const rest = [...ls.slice(0, fill), ...ls.slice(fill + 3)]; const end = rest.findIndex((l) => l.includes("Jars sealed")) + 1; return [...rest.slice(0, end), ...card, ...rest.slice(end)]; } });
  const across = (d: DeckFolder): string[] => row(d).map(([x], k) => [x ?? 0, words(d)[k] ?? ""] as const).toSorted((a, b) => a[0] - b[0]).map(([, w]) => w);
  expect([moved.not, across(moved)]).toEqual([[], ["**Wash**", "**Seal**", "**Fill**"]]);
});

test("a slide's words go to the places of its new layout, and none is lost where that has fewer", async () => {
  const two = await FOLDER.saved({ 3: at("# ", (l) => l.replace("Title and Content", "Two Content")) });
  expect([places(two, 3, /^left/u), two.slide(3).filter((l) => l.startsWith("  "))]).toEqual([[[0.92, 2, 5.67, 4.76]], ["  • One", "  • Two"]]);
  const one = await FOLDER.saved({ 3: at("# ", (l) => l.replace("Title and Content", "title only")) });
  expect([one.lines(3)[0]?.includes('"Title Only"'), one.slide(3).filter((l) => l.startsWith("  "))]).toEqual([true, ["  • One", "  • Two"]]);
  const no = await FOLDER.saved({ 3: at("# ", (l) => l.replace("Title and Content", "Two rows")) });
  expect([no.same(FOLDER), no.not.length]).toEqual([true, 1]);
});

const HARBOUR = await deckFolder(harbour(), { pictures: { "wide.png": pngOf({ w: 90, h: 30, bands: ["C55A11"] }), "long.png": pngOf({ w: 90, h: 30, bands: ["1F4E79"] }) } });
test("a chart and a picture whose lines stand on another slide go there with their parts, also as their own slide is deleted", async () => {
  const lines = HARBOUR.lines(3);
  const pieces = lines.slice(lines.findIndex((l) => l.includes("chart,")), lines.findIndex((l) => l.includes("Counted at")));
  const was = partsOf(HARBOUR.file).get("/ppt/charts/chart1.xml");
  for (const typed of [{ 3: (ls: string[]): string[] => ls.filter((l) => !pieces.includes(l)) }, { 3: null }]) {
    const s = await HARBOUR.saved({ ...typed, 1: at("notes", (l) => [...pieces, l]) });
    const charts = [...partsOf(s.file)].filter(([p]) => /charts\/chart\d+\.xml$/u.test(p));
    expect([s.not, charts.length, charts[0]?.[1].includes(/<c:v>[^<]*/u.exec(was ?? "")?.[0] ?? "none"), s.slide(1).filter((l) => /^(?:chart|picture)/u.test(l)).length, images(s).length]).toEqual([[], 1, true, 2, 1]);
  }
});

test("a picture keeps its shape where one side is typed and its crop where it is sized, and two change places by their files", async () => {
  const quay = /picture "Quay"/u;
  const crop = await HARBOUR.saved({ 3: at(quay, (l) => `${l} · crop left 10% top 20%`) });
  const big = await crop.saved({ 3: at(quay, (l) => l.replace(/w [\d.]+ h [\d.]+ · crop .*$/u, "w 3.00 h 2.25")) });
  expect([/<a:srcRect[^>]*>/u.exec(xmlOf(big, 3))?.[0], places(big, 3, "picture")[0]?.slice(2)]).toEqual(['<a:srcRect l="10000" t="20000"/>', [3, 2.25]]);
  const whole = await crop.saved({ 3: at(quay, (l) => l.replace(/crop .*$/u, "no crop")) });
  expect(xmlOf(whole, 3)).not.toMatch(/<a:srcRect [lrtb]/u);
  const both = await HARBOUR.saved({ 3: at("notes", (l) => ["picture · x 9 y 2 w 3 h 1: wide.png", "  alt: A wide quay", "picture · x 9 y 4 w 3 h 1: long.png", "  alt: A long quay", l]) });
  const swapped = await both.saved({ 3: (ls) => ls.map((l) => l.replace(/"(long|wide)\.png"/u, (_, n: string) => (n === "long" ? '"wide.png"' : '"long.png"'))) });
  const stand = (d: DeckFolder): string[] => d.slide(3).flatMap((l, k, all) => (/^picture "(?:long|wide)/u.test(l) ? [`${/ y ([\d.]+)/u.exec(l)?.[1]} ${/"(\w+)/u.exec(l)?.[1]} ${all[k + 1]?.trim()}`] : [])).toSorted();
  expect([swapped.not, stand(both), stand(swapped)]).toEqual([[], ["2.00 wide alt: A wide quay", "4.00 long alt: A long quay"], ["2.00 long alt: A long quay", "4.00 wide alt: A wide quay"]]);
});

test("a photo stands upright however the phone was held", async () => {
  const held = [..."12345678"].map((n) => `held-${n}.jpg`).concat("held-6-progressive.jpg", "held-8-restarts.jpg");
  const photos = Object.fromEntries(held.map((f) => [f, new Uint8Array(readFileSync(new URL(`../../../cli/src/testing/pictures/${f}`, import.meta.url)))]));
  const d = await deckFolder(deckOf([{ layout: "Title Only", pieces: [title("Breakwater")] }]), { pictures: photos });
  const s = await d.saved({ 1: at("notes", (l) => [...held.flatMap((f, k) => [`picture · x ${(0.5 + (k % 5) * 2.4).toFixed(2)} y ${k < 5 ? "1.90" : "4.40"} w 2.00 h 2.00: ${f}`, `  alt: The breakwater, ${k + 1}`]), l]) });
  expect([s.not, places(s, 1, "picture").map(([, , w = 0, h = 1]) => (w / h).toFixed(1))]).toEqual([[], held.map(() => "1.3")]);
  // Red, green, blue and yellow, from the top left: what each quarter has most of.
  const quarters = (b: Uint8Array): string => [[0.1, 0.1], [0.6, 0.1], [0.1, 0.6], [0.6, 0.6]].map(([x0 = 0, y0 = 0]) => { const rgb = jpegMeans(b)?.({ x0, y0, x1: x0 + 0.3, y1: y0 + 0.3 })?.rgb ?? "000000"; const [r = 0, g = 0, l = 0] = [0, 2, 4].map((i) => Number.parseInt(rgb.slice(i, i + 2), 16)); return r > 150 ? (g > 150 ? "y" : "r") : l > g ? "b" : "g"; }).join("");
  expect(new Set(images(s).map(quarters))).toEqual(new Set(["rgby"]));
});

test("a picture's caption goes with it and takes its width, and a text further off stays", async () => {
  const under = (name: string, where: At, text: string): GPiece => ({ kind: "shape", name, textBox: true, box: box(...where), body: { paras: [{ runs: [{ text, size: 12 }] }] } });
  const d = await deckFolder(deckOf([{ layout: "Title Only", pieces: [title("Quay"), { kind: "picture", name: "Quay", alt: "Boats at the quay", box: box(1, 1.6, 4, 3), media: 0 }, under("Caption", [1, 4.65, 4, 0.4], "The quay in May"), under("Far", [6, 6, 4, 0.4], "Counted at the gate")] }], { media: [{ w: 80, h: 60, bands: ["1F4E79", "FFC000"] }] }));
  const s = await d.saved({ 1: at("} picture", (l) => l.replace("x 1.00 y 1.60 w 4.00 h 3.00", "x 7.00 y 1.60 w 2.00 h 1.50")) });
  expect([s.not, places(s, 1, "The quay"), places(s, 1, "Counted")]).toEqual([[], [[7, 3.15, 2, 0.4]], places(d, 1, "Counted")]);
});

test("what comes in on a click goes with the piece or the lines it shows, takes a line put in among them, and leaves all else to come as it did", async () => {
  const effect = (id: number, shape: number, lines: string): string =>
    `<p:par><p:cTn id="${id}" presetID="1" presetClass="entr" presetSubtype="0" nodeType="clickEffect" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr><p:cTn id="${id + 1}" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="${shape}">${lines}</p:spTgt></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set></p:childTnLst></p:cTn></p:par>`;
  const lines = (from: number, to: number): string => `<p:txEl><p:pRg st="${from}" end="${to}"/></p:txEl>`;
  const file = withPart(deckOf([{ layout: "Title and Content", pieces: [title("Hedges"), content(["Cut in March", "  Bring the shears", "  Burn the thorn", "Water the roots"]), textBox("Ask", 6.2, "Ask the farm")] }]), "/ppt/slides/slide1.xml", (xml) =>
    xml.replace("</p:sld>", `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${effect(3, 3, lines(0, 2))}${effect(5, 3, lines(3, 3))}${effect(7, 4, "")}</p:childTnLst></p:cTn></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing></p:sld>`),
  );
  const d = await deckFolder(file);
  const shown = (x: DeckFolder): string[] => [...xmlOf(x, 1).matchAll(/<p:spTgt spid="(\d+)"(?:\/>|>(?:<p:txEl><p:pRg st="(\d+)" end="(\d+)"\/>)?)/gu)].map(([, id, from, to]) => (from === undefined ? `${id}` : `${id}: ${from} to ${to}`));
  const after = async (typed: Lines): Promise<string[]> => shown(await d.saved({ 1: typed }));
  expect(shown(d)).toEqual(["3: 0 to 2", "3: 3 to 3", "4"]);
  expect(await after(at("shears", () => []))).toEqual(["3: 0 to 1", "3: 2 to 2", "4"]);
  expect(await after(at("shears", (l) => [l, "    - Oil the pivot"]))).toEqual(["3: 0 to 3", "3: 4 to 4", "4"]);
  expect(await after(at("Water", () => []))).toEqual(["3: 0 to 2", "4"]);
  expect(await after(at("Ask the farm", () => []))).toEqual(["3: 0 to 2", "3: 3 to 3"]);
});

test("a step typed among those of a line of time has a mark, the next number and a line of its own", async () => {
  const steps = await FOLDER.saved({ "slides/90.md": '# slide · layout "Title Only"\ntitle: Jobs\npieces · timeline\n  - heading: Wash\n    text: Jars washed\n  - heading: Fill\n    text: Jars filled\n  - heading: Seal\n    text: Jars sealed\n' });
  const s = await steps.saved({ 4: at("Jars washed", (l) => [l, "  text box", "    **Rinse**", "    Jars rinsed"]) });
  const count = (d: DeckFolder, line: RegExp): number => d.slide(4).filter((l) => line.test(l)).length;
  const numbers = s.slide(4).flatMap((l) => /: \*\*(\d)\*\*$/u.exec(l)?.[1] ?? []);
  expect([s.not, numbers, [/^ {2}line/u, /^ {2}oval/u].map((k) => [count(steps, k), count(s, k)])]).toEqual([[], ["1", "2", "3", "4"], [[2, 3], [3, 4]]]);
  expect(places(s, 4, /^ {2}oval/u)).toEqual(places(s, 4, /\*\*\d\*\*$/u));
});

test("words typed on an arrow stand beside it, on no box, with the look of the other arrows' words", async () => {
  const folder = await deckFolder(deckOf([{ layout: "Title Only", pieces: [title("Steps"), step("Ask", [1, 2, 2, 1]), step("Pay", [6, 2, 2, 1]), step("Toll", [3.1, 1.9, 0.9, 0.5]), step("Sail", [6, 5, 2, 1])] }]));
  const [ask, pay, sail] = ["Ask", "Pay", "Sail"].map((w) => folder.anchor(1, `: ${w}`));
  const from = async (d: DeckFolder, line: string): Promise<DeckFolder> => { const s = await d.saved({ 1: (ls) => ls.flatMap((l) => (l.startsWith("notes") ? [line, l] : [l])) }); expect(s.not).toEqual([]); return s; };
  const one = await from(folder, `arrow from ${ask} right to ${pay} left · straight: Next day`);
  expect(one.slide(1).find((l) => l.endsWith(": Next day"))).toMatch(/^text box .* · beside · /u);
  const [[x = 0, y = 0, w = 0, h = 0] = []] = places(one, 1, ": Next day");
  expect(places(one, 1, /^rectangle/u).filter(([a = 0, b = 0, c = 0, d = 0]) => x + w > a + 0.06 && x < a + c - 0.06 && y + h > b + 0.06 && y < b + d - 0.06)).toEqual([]);
  // The one after it, where a person has made the first one's words another size and colour.
  const own = await one.saved({ 1: at(": Next day", (l) => l.replace(/text [\d.]+ pt/u, "text 11 pt").replace(": Next", " · color C00000: Next")) });
  const two = await from(own, `arrow from ${pay} bottom to ${sail} top · straight: Same day`);
  expect(two.slide(1).find((l) => l.endsWith(": Same day"))).toMatch(/text 11 pt.*C00000/u);
});
