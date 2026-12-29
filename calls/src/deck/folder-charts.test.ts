// A slide's chart changed by the lines under it, and one made of such lines: what each line sets in the chart's own part, the
// looks its series keep, and what is given back because no chart draws it.
import { expect, test } from "vitest";
import { box, type GChart, type GPiece } from "@agentic-office/bench/generator/pptx";
import { make } from "../index.ts";
import { deckOf, partsOf, textBox, title, withPart } from "../testing/deck.ts";
import { deckFolder, type DeckFolder, type SavedFolder } from "../testing/deck-folder.ts";

const CHART: GChart = { title: "Boats", categories: ["Q1", "Q2", "Q3"], series: [{ name: "Gigs", values: [3, 4, 5] }, { name: "Yawls", values: [7, 9, 8] }, { name: "Skiffs", values: [1, 2, 2] }] };
const piece = (chart = 0): GPiece => ({ kind: "chart", name: "Boats", box: box(1, 2, 8, 4), chart });
const FILE = deckOf([{ layout: "Title Only", pieces: [title("Boats"), piece()] }, { layout: "Title Only", pieces: [title("More")] }], { charts: [CHART] });
const FOLDER = await deckFolder(FILE);
const made = await make({ as: "deck" });
if (!made.ok) throw new Error("no new deck");
const NEW = await deckFolder(made.file);
type Lines = (lines: string[]) => string[];
const at = (words: string, to: (line: string) => string | readonly string[]): Lines => (ls) => ls.flatMap((l) => (l.trim().startsWith(words) ? to(l) : [l]));
const under = (...more: readonly string[]): Lines => at("alt:", (l) => [...more, l]);
/** A chart's part: the last one of the file, or by its number. */
const xmlOf = (d: DeckFolder, n?: number): string => [...partsOf(d.file)].filter(([p]) => (n === undefined ? /charts\/chart\d+\.xml$/u : new RegExp(`charts/chart${n}\\.xml$`, "u")).test(p)).at(-1)?.[1] ?? "";
const points = (xml: string): string[] => [...xml.matchAll(/<c:v>([^<]*)/gu)].map((m) => m[1] ?? "");
/** What a chart draws: its categories and each series' values, from its part. */
const drawn = (xml: string): Record<string, string[]> => {
  const of = (s: string, tag: string): string[] => points(new RegExp(`<c:${tag}>.*?</c:${tag}>`, "su").exec(s)?.[0] ?? "");
  const all = [...xml.matchAll(/<c:ser>.*?<\/c:ser>/gsu)].map((m) => m[0]);
  return { "": of(all[0] ?? "", "cat"), ...Object.fromEntries(all.map((s) => [of(s, "tx")[0] ?? "", of(s, "val")])) };
};
/** A new chart of these lines on a slide of its own. */
const added = (kind: string, lines: readonly string[], folder = NEW): Promise<SavedFolder> => folder.saved({ "slides/90.md": `# slide · layout "Title and Content"\ntitle: New\ncontent: chart ${kind}\n${lines.map((l) => `  ${l}`).join("\n")}\n  alt: Boats a quarter\n` });

test("each setting typed under a chart is in its part, stands on its line and goes with it", async () => {
  const settings: readonly (readonly [string, RegExp])[] = [
    ["value axis: 0 to 12", /<c:max val="12"\/><c:min val="0"\/>/u],
    ['axes "Quarter" / "Boats out"', /<a:t>Quarter<.*<a:t>Boats out</su],
    ["data labels", /<c:showVal val="1"\/>/u],
    ["legend: right", /<c:legendPos val="r"\/>/u],
    ["legend: none", /^(?!.*<c:legend>)/su],
    ["number format: 0.00", /<c:numFmt formatCode="0\.00"/u],
    ["stacked", /<c:grouping val="stacked"\/>/u],
    ["100% stacked", /<c:grouping val="percentStacked"\/>/u],
    ["labels: low", /<c:tickLblPos[^>]* val="low"\/>/u],
    ["text colour: C00000", /<a:srgbClr val="C00000"\/>/u],
    ["text size: title 20 pt · category axis 12 pt · value axis 12 pt · legend 12 pt", /sz="2000".*sz="1200"/su],
    ["title: Fleet", /<a:t>Fleet</u],
  ];
  for (const [line, xml] of settings) {
    const key = line.split(":")[0] ?? "";
    const s = await FOLDER.saved({ 1: (ls) => under(`  ${line}`)(ls.filter((l) => !/^ {2}(?:legend|title|text size):/u.test(l) || !l.includes(`${key}:`))) });
    expect([line, s.not, xml.test(xmlOf(s)), xml.test(xmlOf(FOLDER))]).toEqual([line, [], true, false]);
  }
  const labelled = await FOLDER.saved({ 1: under("  data labels", "  value axis: 0 to 12") });
  expect(labelled.slide(1)).toEqual(expect.arrayContaining(["  data labels", "  value axis: 0 to 12"]));
  const off = await labelled.saved({ 1: (ls) => ls.filter((l) => !/^ {2}(?:data labels|value axis:|legend:)/u.test(l)) });
  expect([/<c:showVal val="1"\/>/u, /<c:max /u, /<c:legend>/u].map((r) => r.test(xmlOf(off)))).toEqual([false, false, false]);
});

test("a series taken out, renamed, put in or coloured leaves every other its own look, in the chart and its order", async () => {
  // The second series' line is dashed by hand.
  const folder = await deckFolder(withPart(FILE, "/ppt/charts/chart1.xml", (xml) => xml.replace(/(<c:v>Yawls<.*?<\/c:tx>)/su, '$1<c:spPr><a:ln w="25400"><a:prstDash val="dash"/></a:ln></c:spPr>')));
  const dashed = (d: DeckFolder): string[] => [...xmlOf(d).matchAll(/<c:ser>.*?<\/c:ser>/gsu)].map((m) => `${points(m[0])[0]}${m[0].includes('prstDash val="dash"') ? " dashed" : ""} ${/colour (\w+)/u.exec(d.slide(1).find((l) => l.includes(`"${points(m[0])[0]}"`)) ?? "")?.[1]}`);
  expect(dashed(folder)).toEqual(["Gigs accent1", "Yawls dashed accent2", "Skiffs accent3"]);
  const gone = await folder.saved({ 1: at('series "Gigs"', () => []) });
  expect([dashed(gone), drawn(xmlOf(gone))]).toEqual([["Yawls dashed accent2", "Skiffs accent3"], { "": ["Q1", "Q2", "Q3"], Yawls: ["7", "9", "8"], Skiffs: ["1", "2", "2"] }]);
  const more = await folder.saved({ 1: at('series "Yawls"', (l) => ['  series "Punts": 6 · 6 · 7 · colour C00000', l.replace("Yawls", "Old yawls")]) });
  expect([dashed(more), more.not]).toEqual([["Gigs accent1", "Punts C00000", "Old yawls dashed accent2", "Skiffs accent3"], []]);
});

test("a chart rolls on by a month, a point is emptied, and its own numbers stay where only one beside them changes", async () => {
  const s = await FOLDER.saved({ 1: (ls) => ls.map((l) => (l.startsWith("  categories:") ? "  categories: Q2 · Q3 · Q4" : l.replace(/3 · 4 · 5/u, "4 · 5 · 6").replace("7 · 9 · 8", "9 · 8 · (empty)").replace("1 · 2 · 2", "2 · 2 · 3"))) });
  expect([drawn(xmlOf(s)), s.not]).toEqual([{ "": ["Q2", "Q3", "Q4"], Gigs: ["4", "5", "6"], Yawls: ["9", "8"], Skiffs: ["2", "2", "3"] }, []]);
  // Drawn in whole percentages, a point is more than its line shows.
  const file = withPart(deckOf([{ layout: "Title Only", pieces: [title("Rates"), piece()] }], { charts: [{ ...CHART, series: [{ name: "Gigs", values: [0.123, 0.456, 0.789] }] }] }), "/ppt/charts/chart1.xml", (xml) => xml.replaceAll("<c:formatCode>General<", "<c:formatCode>0%<"));
  const rates = await deckFolder(file);
  const one = await rates.saved({ 1: at('series "Gigs"', (l) => l.replace("46%", "50%")) });
  expect(drawn(xmlOf(one)).Gigs).toEqual(["0.123", "0.5", "0.789"]);
});

test("a series is drawn as a line among the columns, on an axis of its own where asked, and is a column again without the words", async () => {
  const s = await FOLDER.saved({ 1: at('series "Skiffs"', (l) => `${l} · as line · on second axis`) });
  expect([(xmlOf(s).match(/<c:valAx>/gu) ?? []).length, /<c:lineChart>.*Skiffs.*<\/c:lineChart>/su.test(xmlOf(s)), s.not]).toEqual([2, true, []]);
  const back = await s.saved({ 1: at('series "Skiffs"', (l) => l.replace(" · as line · on second axis", "")) });
  expect([(xmlOf(back).match(/<c:valAx>/gu) ?? []).length, xmlOf(back).includes("<c:lineChart>"), drawn(xmlOf(back))]).toEqual([1, false, drawn(xmlOf(FOLDER))]);
});

test("a title goes by the chart's own line too, and what no save makes of a chart is given back with nothing written", async () => {
  const s = await FOLDER.saved({ 1: (ls) => ls.map((l) => l.replace('column, "Boats"', 'column, "Fleet"')) });
  expect(s.slide(1)).toContain("  title: Fleet");
  const wrong: readonly Lines[] = [
    (ls) => ls.map((l) => l.replace("clustered column", "line")),
    under("  wibble: 3"),
    at('series "Gigs"', (l) => l.replace("3 · 4", "3 · 9 · 4")),
    at('series "Gigs"', (l) => l.replace("3 · 4", "3 · four")),
    at('series "Gigs"', (l) => [l, '  series "Gigs": 1 · 1 · 1']),
    at("text size:", (l) => l.replace("title 18", "title 900")),
  ];
  for (const typed of wrong) {
    const no = await FOLDER.saved({ 1: typed });
    expect([no.same(FOLDER), no.not.length]).toEqual([true, 1]);
  }
});

test("a new chart's figures are read as they are typed, with their sign, and drawn in it", async () => {
  const forms: readonly (readonly [string, readonly string[], RegExp])[] = [
    ["£1,200 · £900.50 · (£30)", ["1200", "900.5", "-30"], /"£"#,##0\.00/u],
    ["12% · 9.5% · −3%", ["0.12", "0.095", "-0.03"], /0\.0%/u],
    ["1, 2, 3", ["1", "2", "3"], /#,##0/u],
    ["1 200 · 3 · 4", ["1200", "3", "4"], /#,##0/u],
  ];
  for (const [typed, values, code] of forms) {
    const s = await added("column", ["categories: Q1 · Q2 · Q3", `series "A": ${typed}`]);
    expect([typed, s.not, drawn(xmlOf(s)).A, code.test(xmlOf(s))]).toEqual([typed, [], values, true]);
  }
  const mixed = await added("column", ["categories: Q1 · Q2", 'series "A": 12% · 9']);
  expect([mixed.not.length, xmlOf(mixed)]).toEqual([1, ""]);
  // Hundredths too where the save itself sets the code.
  const typed = await FOLDER.saved({ 1: (ls) => under("  number format: 0%")(ls.map((l) => l.replace("3 · 4 · 5", "30% · 40% · 50%"))) });
  expect(drawn(xmlOf(typed)).Gigs).toEqual(["0.3", "0.4", "0.5"]);
});

test("ten series of a new chart are told apart, and words on a dark slide are light", async () => {
  const s = await added("column", ["categories: Q1 · Q2", ...Array.from({ length: 10 }, (_, k) => `series "S${k}": ${k} · ${k + 1}`)]);
  const colours = [...xmlOf(s).matchAll(/<c:ser>.*?<c:spPr>(.*?)<\/c:spPr>/gsu)].map((m) => m[1]);
  expect([colours.length, new Set(colours).size]).toEqual([10, 10]);
  const dark = await deckFolder(deckOf([{ layout: "Title Only", pieces: [title("Night")], darkColorMap: true }]));
  const night = await dark.saved({ 1: at("notes", (l) => ["chart column · x 1 y 2 w 8 h 4", "  categories: Q1 · Q2", '  series "A": 1 · 2', '  series "B": 1 · 2', "  alt: Boats", l]) });
  expect(night.not).toEqual([]);
  expect((await deckFolder(night.file, { made: true })).flags(1).filter((f) => f.includes("hard to read"))).toEqual([]);
});

test("the names of a chart that goes below zero stand at its low end", async () => {
  const low = await added("column", ["categories: Q1 · Q2", 'series "A": 12 · -4']);
  expect(xmlOf(low)).toMatch(/<c:catAx>.*?<c:tickLblPos[^>]* val="low"\/>/su);
  const falls = await FOLDER.saved({ 1: at('series "Gigs"', (l) => l.replace("3 · 4", "-3 · 4")) });
  expect(xmlOf(falls)).toMatch(/<c:catAx>.*?<c:tickLblPos[^>]* val="low"\/>/su);
});

test("a new chart has the look of the deck's own one", async () => {
  const folder = await deckFolder(withPart(FILE, "/ppt/charts/chart1.xml", (xml) => xml.replace(/(<c:axPos val="l"\/>)/u, '$1<c:majorGridlines><c:spPr><a:ln w="3175"><a:solidFill><a:srgbClr val="ABCDEF"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>').replace(/(<c:title>.*?<a:rPr[^>]*?) b="0"/su, '$1 b="1"')));
  const s = await added("column", ["title: Crews", "categories: Q1 · Q2 · Q3", 'series "A": 1 · 2 · 3'], folder);
  expect([s.not, xmlOf(s, 2).includes("ABCDEF")]).toEqual([[], true]);
});

test("a chart whose lines stand on another slide too is copied in parts of its own, and changed there alone", async () => {
  const lines = FOLDER.lines(1);
  const from = lines.findIndex((l) => l.includes("} chart"));
  const s = await FOLDER.saved({ 2: at("notes", (l) => [...lines.slice(from, -1).map((x) => x.replace("3 · 4 · 5", "3 · 4 · 6")), l]) });
  expect([drawn(xmlOf(s, 1)).Gigs, drawn(xmlOf(s, 2)).Gigs, s.not]).toEqual([["3", "4", "5"], ["3", "4", "6"], []]);
  expect([...partsOf(s.file).keys()].filter((p) => p.includes("/embeddings/"))).toHaveLength(2);
});

const WEEKS = Array.from({ length: 40 }, (_, k) => `W${k + 1}`);
const LONG = await deckFolder(deckOf([{ layout: "Title Only", pieces: [title("Boats"), piece()] }], { charts: [{ title: "Boats", categories: WEEKS, series: [{ name: "Gigs", values: WEEKS.map((_, k) => k) }, { name: "Yawls", values: WEEKS.map((_, k) => 2 * k) }] }] }));
const POINTS = `charts/${LONG.anchor(1, "chart,").slice(1, -1)}.md`;
test("a chart of forty points has a file of them all, where rows and columns are changed, put in and taken out", async () => {
  expect(LONG.lines(POINTS).slice(1, 4)).toEqual(["|  | Gigs | Yawls |", "| W1 | 0 | 0 |", "| W2 | 1 | 2 |"]);
  const s = await LONG.saved({ [POINTS]: (ls) => ls.flatMap((l) => (l.startsWith("| W2 ") ? [l.replace("W2", "Week 2")] : l.startsWith("| W3 ") ? [] : l.startsWith("| W40 ") ? [l, "| W41 | 7 | 8 |"] : [l])) });
  const now = drawn(xmlOf(s));
  expect([s.not, now[""]?.length, now[""]?.slice(0, 3), now.Gigs?.slice(0, 3), now.Yawls?.at(-1)]).toEqual([[], 40, ["W1", "Week 2", "W4"], ["0", "1", "3"], "8"]);
  const one = await LONG.saved({ [POINTS]: (ls) => ls.map((l, k) => (k === 0 ? l : l.replace(/\|[^|]*\|$/u, "|"))) });
  expect(Object.keys(drawn(xmlOf(one)))).toEqual(["", "Gigs"]);
  // Changed there and on its lines too, or in a row that is short, it is not written.
  const both: Lines = at('series "Gigs"', (l) => l.replace("0 · 1 ·", "5 · 1 ·"));
  for (const typed of [{ 1: both, [POINTS]: at("| W1 |", () => "| W1 | 6 | 0 |") }, { [POINTS]: at("| W9 |", () => "| W9 | 77 |") }, { [POINTS]: at("| W9 |", () => "| W9 | many | 16 |") }]) {
    const no = await LONG.saved(typed);
    expect([no.same(LONG), no.not.length > 0]).toEqual([true, true]);
  }
});

test("dates along a chart's axis are read as days and stay days, one more among them", async () => {
  const days = [46_143, 46_174, 46_204];
  const file = withPart(FILE, "/ppt/charts/chart1.xml", (xml) =>
    xml.replaceAll(/<c:cat><c:strRef>(<c:f>[^<]*<\/c:f>).*?<\/c:cat>/gsu, `<c:cat><c:numRef>$1<c:numCache><c:formatCode>yyyy\\-mm\\-dd</c:formatCode><c:ptCount val="3"/>${days.map((d, k) => `<c:pt idx="${k}"><c:v>${d}</c:v></c:pt>`).join("")}</c:numCache></c:numRef></c:cat>`).replaceAll(/(<\/?c:)catAx>/gu, "$1dateAx>"));
  const folder = await deckFolder(file);
  expect(folder.slide(1)).toContain("  categories: 2026-05-01 · 2026-06-01 · 2026-07-01");
  const s = await folder.saved({ 1: (ls) => ls.map((l) => (l.startsWith("  categories:") ? `${l} · 2026-09-15` : l.replace(/^( {2}series "\w+": \d+ · \d+ · \d+)/u, "$1 · 6"))) });
  expect([s.not, drawn(xmlOf(s))[""], /<c:cat><c:numRef>/u.test(xmlOf(s))]).toEqual([[], [...days, 46_280].map(String), true]);
});

test("a table is written over by a chart in its place, and stands where the chart is not written", async () => {
  const folder = await deckFolder(deckOf([{ layout: "Title Only", pieces: [title("Boats"), { kind: "table", name: "Fees", box: box(1, 2, 8, 2), rows: [["Boat", "Fee"], ["Gig", "3"], ["Yawl", "4"]] }, textBox("Note", 6.4, "Ask at the gate")] }]));
  const typed = (figures: string) => (ls: string[]): string[] => ls.flatMap((l) => (/\} table/u.test(l) ? ["chart column · x 1 y 2 w 8 h 3", "  categories: Gig · Yawl", `  series "Fee": ${figures}`, "  alt: Fees"] : /^ {2}(?:\||alt)/u.test(l) ? [] : [l]));
  const s = await folder.saved({ 1: typed("3 · 4") });
  const no = await folder.saved({ 1: typed("3 · four") });
  expect([[xmlOf(s) !== "", partsOf(s.file).get("/ppt/slides/slide1.xml")?.includes("<a:tbl>")], no.same(folder)]).toEqual([[true, false], true]);
});

test("figures and names parted by commas are told apart by how many there are, and a place left empty is a point with none", async () => {
  const lists: readonly (readonly [names: string, typed: string, read: string, noted: number])[] = [
    ["Goole, quay", "120,180", "120 · 180", 1],
    ["Leith, dock; Goole, quay", "1,200; 1,350", "1,200 · 1,350", 0],
    ["May, June, July", "40, , 62", "40 · (empty) · 62", 0],
  ];
  for (const [names, typed, read, noted] of lists) {
    const s = await added("column", [`categories: ${names}`, `series "A": ${typed}`]);
    expect([s.not, s.slide(s.slides.length).find((l) => l.includes('series "A"')), s.noted.length]).toEqual([[], `  series "A": ${read} · colour accent1`, noted]);
  }
});
