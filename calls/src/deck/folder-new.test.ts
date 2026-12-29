// New pieces typed on a slide's file with no name: shapes, arrows, pictures, drawings, cards and a timeline, each made as
// its line says, in the deck's look, or given back with nothing written.
import { expect, test } from "vitest";
import { pngOf } from "@agentic-office/bench/generator/pptx";
import { make } from "../index.ts";
import { content, deckOf, harbour, partsOf, textBox, title } from "../testing/deck.ts";
import { deckFolder, type DeckFolder, type SavedFolder } from "../testing/deck-folder.ts";

const FOLDER = await deckFolder(harbour(), { pictures: { "boat.png": pngOf({ w: 90, h: 60, bands: ["C55A11"] }) } });
const made = await make({ as: "deck" });
if (!made.ok) throw new Error("no new deck");
/** ao's own new deck, which has no look of a person's to follow. */
const NEW = await deckFolder(made.file);
/** A slide of these lines after the last one, and its number. */
const added = async (lines: readonly string[], layout = "Title Only", folder: DeckFolder = FOLDER): Promise<SavedFolder> => folder.saved({ "slides/90.md": `# slide · layout "${layout}"\ntitle: New\n${lines.join("\n")}\n` });
const last = (s: DeckFolder): string[] => s.slide(s.slides.length);
const xmlOf = (s: DeckFolder, n = s.slides.length): string => partsOf(s.file).get(`/ppt/slides/slide${n}.xml`) ?? "";
const boxes = (lines: readonly string[]): number[][] => lines.flatMap((l) => { const m = / x ([\d.]+) y ([\d.]+) w ([\d.]+) h ([\d.]+)/u.exec(l); return m === null ? [] : [m.slice(1).map(Number)]; });

test("a shape is made by its name at its box, with its words, its fill and its paragraphs", async () => {
  const s = await added(['oval "A" · x 1 y 2 w 2 h 1 · fill accent2: Start', "diamond · x 5 y 2 w 2 h 1.5: Ready?", "rounded rectangle · x 9 y 2 w 2 h 1", "  First", "  Second", "arrow · x 6 y 6 w 4 h 0", "text box · x 1 y 6 w 4 h 0.5 · text 14 pt: By two of the crew"]);
  expect([s.not, last(s).filter((l) => !l.startsWith("#") && !/^title|^notes|^ {2}New/u.test(l)).map((l) => l.replace(/ · fits.*?(?=: |$)/u, ""))]).toEqual([[], ["oval · x 1.00 y 2.00 w 2.00 h 1.00: Start", "diamond · x 5.00 y 2.00 w 2.00 h 1.50: Ready?", "rounded rectangle · x 9.00 y 2.00 w 2.00 h 1.00", "  First", "  Second", "arrow · x 6.00 y 6.00 w 4.00 h 0.00", "text box · x 1.00 y 6.00 w 4.00 h 0.50: By two of the crew"]]);
  expect([...xmlOf(s).matchAll(/prst="(\w+)"/gu)].map((m) => m[1])).toEqual(["ellipse", "diamond", "roundRect", "straightConnector1", "rect"]);
  // The words on the fill are of the colour that reads there.
  expect(last(s).find((l) => l.startsWith("oval"))).toContain("words bg1 on accent2");
  const wrong = await added(["oval · x 1 y 2: Start"]);
  expect([wrong.not.length, last(wrong).some((l) => l.startsWith("oval"))]).toEqual([1, false]);
});

test("a new shape has the look of the slide's own ones, and one under a group's line is of the group", async () => {
  const own = (name: string, x: number): Parameters<typeof deckOf>[0][number]["pieces"][number] => ({ kind: "shape", name, geom: "roundRect", box: { x: x * 914_400, y: 1_828_800, w: 1_828_800, h: 914_400 }, fill: { rgb: "FFE699" }, body: { paras: [{ runs: [{ text: name, size: 16, color: { rgb: "7F6000" } }], align: "ctr" }] } });
  const folder = await deckFolder(deckOf([{ layout: "Title Only", pieces: [title("Steps"), own("Ask", 1), own("Pay", 4)] }, { layout: "Title Only", pieces: [title("Team"), { kind: "group", name: "Crew", box: { x: 914_400, y: 1_828_800, w: 6_400_800, h: 914_400 }, children: [own("Ann", 1), own("Bob", 4)] }] }]));
  const s = await folder.saved({ 1: (ls) => ls.flatMap((l) => (l.includes(": Pay") ? [l, "rounded rectangle · x 7 y 2 w 2 h 1: Sail"] : [l])), 2: (ls) => ls.flatMap((l) => (l.includes(": Bob") ? [l, "  rounded rectangle · x 7 y 2 w 2 h 1: Cat"] : [l])) });
  const strip = (l: string | undefined): string => l?.replace(/x [\d.]+|: .*$/gu, "") ?? "";
  for (const [n, a, b] of [[1, "Pay", "Sail"], [2, "Bob", "Cat"]] as const) expect(strip(s.slide(n).find((l) => l.endsWith(`: ${b}`)))).toBe(strip(s.slide(n).find((l) => l.endsWith(`: ${a}`))));
  expect([s.not, /<p:grpSp>.*Bob.*Cat.*<\/p:grpSp>/su.test(xmlOf(s, 2))]).toEqual([[], true]);
});

test("an arrow joins two pieces by their words at the sides that face each other, glued to both, its words beside it", async () => {
  const s = await added(['rectangle "A" · x 1 y 2 w 2 h 1: Start', "rectangle · x 5 y 2 w 2 h 1: Ready?", "rectangle · x 5 y 5 w 2 h 1: End", 'arrow from "Start" to "Ready?": Yes', 'line from "Ready?" to "End" · dashed · outline 3 pt C00000']);
  const [first = "", second = ""] = [...xmlOf(s).matchAll(/<p:cxnSp>.*?<\/p:cxnSp>/gsu)].map((m) => m[0]);
  // A rectangle's sides: 0 top, 1 left, 2 bottom, 3 right.
  expect([/<a:stCxn id="\d+" idx="3"\/><a:endCxn id="\d+" idx="1"\/>/u.test(first), /<a:tailEnd type="triangle"/u.test(first), /idx="2"\/><a:endCxn id="\d+" idx="0"/u.test(second), /tailEnd type="[^n]/u.test(second), /w="38100".*C00000.*prstDash val="dash"/su.test(second)]).toEqual([true, true, true, false, true]);
  expect([s.not, last(s).find((l) => l.endsWith(": Yes"))]).toEqual([[], expect.stringContaining("beside")]);
  const lost = await added(["rectangle · x 1 y 2 w 2 h 1: Start", 'arrow from "Start" to "Nowhere"']);
  expect([lost.not.length, xmlOf(lost).includes("cxnSp")]).toEqual([1, false]);
});

test("a picture stands whole in its box or cropped to fill it, and needs a file and words for who cannot see it", async () => {
  const s = await added(["picture · x 9 y 2 w 2 h 2: boat.png", "  alt: A boat", "picture · x 9 y 5 w 2 h 2 · crop to fill: boat.png", "  alt: Another"]);
  expect(last(s).filter((l) => /picture|alt/u.test(l))).toEqual(['picture "boat.png" · x 9.00 y 2.33 w 2.00 h 1.33', "  alt: A boat", 'picture "boat.png" · x 9.00 y 5.00 w 2.00 h 2.00 · crop left 16.7% right 16.7%', "  alt: Another"]);
  expect([...partsOf(s.file).keys()].filter((p) => p.includes("/media/")).length).toBe(2);
  // With no box it takes the free part of its place.
  expect(boxes(last(await added(["content: picture: boat.png", "  alt: A boat"], "Title and Content"))).at(-1)).toEqual([3.1, 2, 7.14, 4.76]);
  for (const lines of [["picture · x 1 y 2 w 2 h 2: boat.png"], ["picture · x 1 y 2 w 2 h 2: gone.png", "  alt: A boat"]]) {
    const not = await added(lines);
    expect([not.not.length, xmlOf(not).includes("<p:pic>")]).toEqual([1, false]);
  }
});

test("another file at the end of a picture's line takes its place in the frame, a crop on the line cuts it, and the alt text stays", async () => {
  const s = await FOLDER.saved({ 3: (ls) => ls.map((l) => (l.includes('picture "Quay"') ? `${l} · crop to fill: boat.png` : l)) });
  expect(s.slide(3).filter((l) => /picture|quay/u.test(l))).toEqual([expect.stringMatching(/^picture "Quay" · x 6\.50 y 2\.00 w 2\.00 h 1\.50 · crop left/u), "  alt: Boats at the quay"]);
  const cut = await FOLDER.saved({ 3: (ls) => ls.map((l) => (l.includes('picture "Quay"') ? `${l} · crop left 10% top 20%` : l)) });
  expect(xmlOf(cut, 3)).toMatch(/<a:srcRect l="10000" t="20000"\/>/u);
});

test("a drawing typed as SVG is native shapes in one group, and what has no shape is named", async () => {
  const s = await added(['drawing "Dots" · x 1.00 y 2.00 w 6.00 h 3.00', '  <circle cx="36" cy="36" r="30" fill="accent1"/>', '  <rect x="100" y="6" width="80" height="60" fill="none" stroke="C00000"/>', '  <text x="140" y="40" text-anchor="middle" font-size="14">Four</text>', "  alt: Two dots"]);
  expect(last(s).slice(3, -1).map((l) => l.replace(/ · fits.*(?=: )/u, ""))).toEqual([expect.stringMatching(/^group "Dots" · x 1\.08 y 2\.08/u), "  alt: Two dots", "  oval · x 1.08 y 2.08 w 0.83 h 0.83 · fill accent1", "  rectangle · x 2.39 y 2.08 w 1.11 h 0.83: Four"]);
  // A curve, a line with its arrowhead, words that never wrap and a group in it are PowerPoint's own too.
  const lock = await added(['drawing "Lock" · x 9.00 y 2.00 w 3.00 h 3.00', '  <svg viewBox="0 0 200 200">', '  <path d="M0 0 C 0 40 100 40 100 0 L 120 60 Z" fill="accent1"/>', '  <line x1="0" y1="100" x2="150" y2="100" stroke="accent2" stroke-width="4" marker-end="url(#h)"/>', '  <text x="10" y="150" font-size="20">Upper lock</text>', '  <g id="oak"><circle cx="50" cy="180" r="10" fill="accent3"/><rect x="80" y="170" width="20" height="20"/></g>', "  </svg>", "  alt: A lock"]);
  expect([lock.not, last(lock).slice(5, -1).map((l) => l.split(" · ")[0])]).toEqual([[], ["  freeform", "  arrow", "  text box", '  group "oak"', "    oval", "    rectangle"]]);
  expect(xmlOf(lock).match(/<a:custGeom>|<p:cxnSp>|<a:tailEnd[^>]*>|wrap="none"/gu)).toEqual(["<a:custGeom>", "<p:cxnSp>", '<a:tailEnd type="triangle"/>', 'wrap="none"']);
  const open = await added(['drawing "Dots" · x 1.00 y 2.00 w 6.00 h 3.00', "  <g><circle cx='36' cy='36' r='30'/>", "  alt: Two dots"]);
  expect([open.not.length > 0, xmlOf(open).includes("<p:grpSp>")]).toEqual([true, false]);
});

const CARDS = ["pieces · row", "- label: One", "  stat: 71%", "  heading: Boats out", "  text: Most of them by noon", "- heading: Crews", "  text: Twelve in all", "  badge: New", "  tone: accent", "- heading: Tar", "  text: Low", "  icon: anchor", "  tone: dark"];
test("cards stand side by side at one height, each word of them inside its card, with a badge, an icon and a tone where asked", async () => {
  const s = await added(CARDS);
  const lines = last(s);
  const cards = lines.filter((l) => l.startsWith("  rounded rectangle") && !l.includes("fill accent2"));
  const [a = [], b = [], c = []] = boxes(cards);
  expect([cards.length, new Set([a, b, c].map((x) => `${x[1]} ${x[2]} ${x[3]}`)).size, Math.abs((b[0] ?? 0) - (a[0] ?? 0) - ((c[0] ?? 0) - (b[0] ?? 0))) < 0.02]).toEqual([3, 1, true]);
  expect([s.not, cards.every((l) => l.includes("· fits"))]).toEqual([[], true]);
  expect(lines.filter((l) => l.startsWith("    ")).map((l) => l.trim())).toEqual(["**One**", "**71%**", "**Boats out**", "Most of them by noon", "**Crews**", "Twelve in all", "**Tar**", "Low", "alt: anchor icon"]);
  expect([lines.some((l) => l.endsWith(": **New**")), ...cards.map((l) => / on (\w+)$/u.exec(l)?.[1])]).toEqual([true, "bg2", "accent1", "tx2"]);
});

test("pieces go in a grid, under each other or along a line of time, and a line that is no part of a piece is given back", async () => {
  const steps = ["- heading: May", "  text: Moor", "- heading: June", "  text: Sail", "- heading: July", "  text: Race", "- heading: August", "  text: Rest"];
  const [grid, column, time] = [last(await added(["pieces · grid 2", ...steps])), last(await added(["pieces · column", ...steps])), await added(["pieces · timeline", ...steps])];
  const [across, down] = [grid, column].map((ls) => { const b = boxes(ls.filter((l) => l.startsWith("  rounded"))); return [new Set(b.map((x) => x[0])).size, new Set(b.map((x) => x[1])).size]; });
  expect([across, down]).toEqual([[2, 2], [1, 4]]);
  const dots = boxes(last(time).filter((l) => l.startsWith("  oval")));
  expect([dots.length, new Set(dots.map((d) => d[1])).size, last(time).filter((l) => /^ {4}\S/u.test(l)).map((l) => l.trim())]).toEqual([4, 1, ["**May**", "Moor", "**June**", "Sail", "**July**", "Race", "**August**", "Rest"]]);
  const wrong = await added(["pieces · row", "- heading: Ask", "  wibble: 3"]);
  expect([wrong.not.length > 0, last(wrong).some((l) => l.includes("Ask"))]).toEqual([true, false]);
});

test("cards that their place cannot hold at a size that reads are not written", async () => {
  const long = Array.from({ length: 6 }, (_, k) => [`- heading: Step ${k + 1}`, `  text: ${"The boats are counted at the gate each evening and the book is signed by two of the crew. ".repeat(6)}`]).flat();
  const s = await added(["pieces · row · x 1 y 2 w 11 h 1.5", ...long]);
  expect([s.not.length > 0, last(s).some((l) => l.startsWith("group"))]).toEqual([true, false]);
});

test("a table takes its place with its first row as its header, and in a new deck its figures stand right and its total apart", async () => {
  const rows = ["  | Boat | Fee | Paid |", "  | Gig | 120 | £10 |", "  | Yawl | 1,180 | £5 |", "  | Total | 1,300 | £15 |"];
  const s = await added(["content: table", ...rows], "Title and Content", NEW);
  const xml = xmlOf(s);
  expect([s.not, last(s).filter((l) => l.startsWith("  |")).map((l) => l.replaceAll("**", "")), /<a:tblPr [^>]*firstRow="1"/u.test(xml)]).toEqual([[], rows, true]);
  const cells = [...xml.matchAll(/<a:tc>.*?<\/a:tc>/gsu)].map((m) => (/<a:pPr[^>]*algn="r"/u.test(m[0]) ? "r" : "l"));
  expect(cells).toEqual(["l", "r", "r", "l", "r", "r", "l", "r", "r", "l", "r", "r"]);
  expect(xml).toMatch(/<a:tblPr [^>]*lastRow="1"/u);
  // Rows of dashes under the head, as Markdown has them, are none; a size, widths and lines go by its line.
  const beside = await added(["table · x 1 y 2 w 6 h 2 · widths 4.00, 2.00 in · lines 1 pt C00000 between rows · text 16 pt", "| Boat | Fee |", "|---|---|", "| Gig | 120 |"]);
  expect(last(beside).filter((l) => /table|\|/u.test(l))).toEqual([expect.stringMatching(/^table 2 × 2 · x 1\.00 y 2\.00 w 6\.00 .*widths 4\.00, 2\.00 in.*lines 1 pt C00000 between rows/u), "  | Boat | Fee |", "  | Gig | 120 |"]);
});

test("a chart is of the kind its line names, with every value in it and in its workbook, and one its values cannot make is not written", async () => {
  const chart = (kind: string, ...more: string[]): string[] => [`content: chart ${kind}`, "  title: Boats", "  categories: Q1 · Q2", '  series "Gigs": 10 · 20', '  series "Yawls": 1.5 · 2.5', ...more, "  alt: Boats a quarter"];
  for (const [kind, tag, more] of [["column", /<c:barDir val="col"\/>/u], ["bar", /<c:barDir val="bar"\/>/u], ["line", /<c:lineChart>/u], ["stacked column", /<c:grouping val="stacked"\/>/u], ["column", /<c:barChart>.*<c:lineChart>/su, '  series "Rate": 3 · 4 · as line · on second axis']] as const) {
    const s = await added(chart(kind, ...(more === undefined ? [] : [more])), "Title and Content");
    const xml = [...partsOf(s.file)].filter(([p]) => /charts\/chart\d+\.xml$/u.test(p)).at(-1)?.[1] ?? "";
    expect([kind, s.not, tag.test(xml), ["10", "20", "1.5", "2.5"].every((v) => xml.includes(`<c:v>${v}</c:v>`)), xml.includes("<c:externalData")]).toEqual([kind, [], true, true, true]);
  }
  const pie = await added(chart("pie"), "Title and Content");
  expect([pie.not.length, pie.slides.length]).toEqual([1, 3]);
});

test("an empty place takes a table, a chart, cards or a picture, and an odd line of a new slide waits beside the slide that is made", async () => {
  const folder = await deckFolder(deckOf([{ layout: "Title and Content", pieces: [title("Fees"), content([])] }]));
  for (const [line, more, seen] of [["content: table", ["  | Boat | Fee |", "  | Gig | 120 |"], /<a:tbl>/u], ["content: chart column", ["  categories: Q1 · Q2", '  series "A": 1 · 2', "  alt: Boats"], /<c:chart /u], ["content: pieces · row", ["  - heading: Ask", "  - heading: Pay"], /<p:grpSp>/u]] as const) {
    const s = await folder.saved({ 1: (ls) => ls.flatMap((l) => (l.includes("} content") ? [line, ...more] : l.includes("⚑") ? [] : [l])) });
    expect([line, s.not, seen.test(xmlOf(s, 1)), [...xmlOf(s, 1).matchAll(/<p:sp>/gu)].length - [...xmlOf(s, 1).matchAll(/<p:grpSp>.*<\/p:grpSp>/gsu)].reduce((n, m) => n + m[0].split("<p:sp>").length - 1, 0)]).toEqual([line, [], true, 1]);
  }
  const some = await added(["text box · x 1 y 6 w 4 h 0.5 · wibble: No", "text box · x 6 y 6 w 4 h 0.5: Yes"]);
  expect([some.not.length, some.slides.length, last(some).filter((l) => l.startsWith("text box")).map((l) => l.split(": ")[1]), [...some.left.values()].some((t) => t.includes("wibble"))]).toEqual([1, 4, ["Yes"], true]);
});

test("a slide's own text box typed on it twice, once at another box, is copied in its look", async () => {
  const folder = await deckFolder(deckOf([{ layout: "Title Only", pieces: [title("Berths"), textBox("Red", 3, "North quay", { color: { rgb: "C00000" }, size: 30 })] }]));
  const s = await folder.saved({ 1: (ls) => ls.flatMap((l) => (l.includes("North quay") ? [l, l.replace("y 3.00", "y 5.00").replace("North", "South")] : [l])) });
  const [north = "", south = ""] = s.slide(1).filter((l) => l.includes("quay"));
  expect([south.replace("South", "North").replace("y 5.00", "y 3.00"), s.not]).toEqual([north, []]);
});
