// The lines of a slide's file typed otherwise: what each fact, mark and sign on them makes of the file, how lines move, are
// copied and are typed anew, and what becomes of a line that no save can write.
import { expect, test } from "vitest";
import { content, deckOf, harbour, partsOf, textBox, title, withPart } from "../testing/deck.ts";
import { bare, deckFolder, type DeckFolder, type SavedFolder } from "../testing/deck-folder.ts";

const HARBOUR = harbour();
const FOLDER = await deckFolder(HARBOUR);
type Lines = (lines: string[]) => string[];
/** The lines that hold these words made others; `[]` takes them out. */
const at = (words: string | RegExp, to: (line: string) => string | readonly string[]): Lines => (ls) => ls.flatMap((l) => (typeof words === "string" ? l.includes(words) : words.test(l)) ? to(l) : [l]);
const xmlOf = (d: DeckFolder, n: number): string => partsOf(d.file).get(`/ppt/slides/slide${n}.xml`) ?? "";
/** The words of a slide's paragraphs as the file has them. */
const linesOf = (d: DeckFolder, n: number): string[] => d.slide(n).filter((l) => l.startsWith("  "));
const GATE = "Counted at the gate";

test("each fact typed on a box's line is that look of its words or its shape, and the folder says so again", async () => {
  const facts: readonly (readonly [string, RegExp, string?])[] = [
    ["text 24 pt", /sz="2400"/u],
    ["centered", /algn="ctr"/u],
    ["right-aligned", /algn="r"/u],
    ["anchored middle", /anchor="ctr"/u],
    ["line 1.5", /<a:lnSpc><a:spcPct val="150000"\/>/u],
    ["6 pt after", /<a:spcAft><a:spcPts val="600"\/>/u],
    ["font Georgia", /<a:latin typeface="Georgia"/u],
    ["words accent2", /<a:schemeClr val="accent2"\/>/u],
    ["words FFFFFF on 14304A", /<a:schemeClr val="dk2"\/><\/a:solidFill><\/p:spPr>.*<a:schemeClr val="lt1"\/>/u, "words lt1 on dk2"],
    ["fill DDE6EE", /<a:srgbClr val="DDE6EE"\/>/u, "words 1B1F2A on DDE6EE"],
    ["bold", / b="1"/u, `**${GATE}**`],
    ["link https://example.org/x", /<p:cNvPr [^>]*><a:hlinkClick /u],
    ["outline 2 pt accent1", /<a:ln w="25400"><a:solidFill><a:schemeClr val="accent1"\/>/u, ""],
  ];
  for (const [fact, xml, shown = fact] of facts) {
    const s = await FOLDER.saved({ 3: at(GATE, (l) => l.replace(": Counted", ` · ${fact}: Counted`)) });
    const box = /<p:sp><p:nvSpPr><p:cNvPr id="\d+" name="Source".*?<\/p:sp>/su.exec(xmlOf(s, 3))?.[0] ?? "";
    expect([fact, s.not, xml.test(box), s.slide(3).find((l) => l.includes(GATE))?.includes(shown)]).toEqual([fact, [], true, true]);
  }
});

test("a fact that no save writes is given back with its line, whose other changes are written, and one ao works out is none", async () => {
  const s = await FOLDER.saved({ 3: at(GATE, (l) => l.replace(": Counted at", " · wibble: Seen at")), 1: at("Fees rise", (l) => l.replace("3%", "4%")) });
  expect(s.not).toEqual([expect.stringContaining('"wibble"')]);
  expect([linesOf(s, 1)[0], s.slide(3).some((l) => l.endsWith(": Seen at the gate"))]).toEqual(["  • Fees rise by 4%", true]);
  expect((await FOLDER.saved({ 3: at(GATE, (l) => l.replace("fits", "fits, 1.00 in free")) })).same(FOLDER)).toBe(true);
});

test("a box stands where its numbers say or in the middle, and never wholly off the slide", async () => {
  const s = await FOLDER.saved({ 3: at(GATE, (l) => l.replace("x 1.00 y 6.00 w 7.00", "x center y 6.20 w 6.00")) });
  expect(s.slide(3).find((l) => l.includes(GATE))).toContain("x 3.67 y 6.20 w 6.00 h 0.60");
  const off = await FOLDER.saved({ 3: at(GATE, (l) => l.replace("x 1.00", "x 90.00")) });
  expect([off.same(FOLDER), off.not.length]).toEqual([true, 1]);
});

test("the order of the lines is the order in which the pieces are drawn", async () => {
  const s = await FOLDER.saved({ 3: (ls) => [ls[0] ?? "", ...ls.filter((l) => l.includes(GATE)), ...ls.slice(1).filter((l) => !l.includes(GATE))] });
  expect(s.slide(3)[1]).toContain(GATE);
  expect([...xmlOf(s, 3).matchAll(/<p:cNvPr id="\d+" name="(Source|Title 1|Boats|Quay)"/gu)].map((m) => m[1])).toEqual(["Source", "Title 1", "Boats", "Quay"]);
});

test("a deeper line is a level down, one with no bullet draws none, and new ones have the mark or the number typed", async () => {
  const s = await FOLDER.saved({ 1: (ls) => ls.flatMap((l) => (l.includes("Winter") ? [`  ${l}`, "  Plain", "  • Dues", "    • In May", "  1. Ask", "  2. Pay"] : l.includes("Fees rise") ? [l.replace("• ", "")] : [l])) });
  expect([linesOf(s, 1).slice(0, -2), s.not]).toEqual([["  Fees rise by 3%", "    ◦ For boats over 8 m", "    ◦ Winter **storage** stays free", "  Plain", "  • Dues", "    ◦ In May", "  1. Ask", "  2. Pay"], []]);
  const paras = [...xmlOf(s, 1).matchAll(/<a:p>.*?<\/a:p>/gsu)].map((m) => [/lvl="(\d)"/u.exec(m[0])?.[1] ?? "0", /<a:bu(None|AutoNum|Char)/u.exec(m[0])?.[1] ?? ""].join(" "));
  expect(paras.slice(1)).toEqual(["0 None", "1 ", "1 ", "0 None", "0 ", "1 ", "0 AutoNum", "0 AutoNum"]);
  // A list may begin at another number.
  const from = await FOLDER.saved({ 1: at("Winter", (l) => [l, "  3. Ask", "  4. Pay"]) });
  expect(xmlOf(from, 1)).toMatch(/<a:buAutoNum type="arabicPeriod" startAt="3"\/>/u);
});

test("marks set and take off the look of the words they stand round, and leave the others", async () => {
  const s = await FOLDER.saved({ 1: (ls) => ls.map((l) => l.replace("Fees rise by 3%", "<u>Fees</u> ~~rise~~ *by* 3% a m<sup>2</sup>").replace("**storage**", "storage")) });
  expect(linesOf(s, 1)).toEqual(expect.arrayContaining(["  • <u>Fees</u> ~~rise~~ *by* 3% a m<sup>2</sup>", "  • Winter storage stays free"]));
  const runs = [...xmlOf(s, 1).matchAll(/<a:rPr([^>]*)\/?>(?:(?!<a:t>).)*<a:t>([^<]*)/gu)].map((m) => [m[2]?.trim(), /( (?:u="sng"|strike="sngStrike"|i="1"|b="1"|baseline="30000"))/u.exec(m[1] ?? "")?.[1]?.trim() ?? ""]);
  expect(runs.filter(([, look]) => look !== "")).toEqual([["Fees", 'u="sng"'], ["rise", 'strike="sngStrike"'], ["by", 'i="1"'], ["2", 'baseline="30000"']]);
});

test("a no-break space, a line's break, a tab and a paragraph's end are typed by their signs and stand in the file as such", async () => {
  const s = await FOLDER.saved({ 1: at("Fees rise", (l) => l.replace("Fees rise by 3%", "5⍽kg↵of⇥tar¶ and rope")) });
  expect(linesOf(s, 1).slice(0, 2)).toEqual(["  • 5⍽kg↵of⇥tar", "  • and rope"]);
  expect(xmlOf(s, 1)).toMatch(/<a:t>5\u00A0kg<\/a:t><\/a:r><a:br>.*?<a:t>of\ttar<\/a:t>/su);
});

test("a link leads to a page or to a slide by its place, goes with its brackets, and one to no whole address is not made", async () => {
  const s = await FOLDER.saved({ 1: at("Fees rise", (l) => l.replace("Fees rise", "[Fees](https://example.org/fees) rise as [counted](slide 3)")) });
  expect([linesOf(s, 1)[0], s.not]).toEqual(["  • [Fees](https://example.org/fees) rise as [counted](slide3.xml) by 3%", []]);
  expect(partsOf(s.file).get("/ppt/slides/_rels/slide1.xml.rels")).toMatch(/Target="https:\/\/example\.org\/fees" TargetMode="External"/u);
  const plain = await s.saved({ 1: at("Fees", (l) => l.replace("[Fees](https://example.org/fees)", "Fees")) });
  expect([linesOf(plain, 1)[0], partsOf(plain.file).get("/ppt/slides/_rels/slide1.xml.rels")?.includes("example.org")]).toEqual(["  • Fees rise as [counted](slide3.xml) by 3%", false]);
  const bad = await FOLDER.saved({ 1: at("Fees rise", (l) => l.replace("Fees rise", "[Dues](example) rise")) });
  expect([linesOf(bad, 1)[0], bad.noted.length]).toEqual(["  • Dues rise by 3%", 1]);
  // A slide that goes takes the links that lead to it along.
  const gone = await s.saved({ 3: null });
  expect([linesOf(gone, 1)[0], partsOf(gone.file).get("/ppt/slides/_rels/slide1.xml.rels")?.includes("slide3")]).toEqual(["  • [Fees](https://example.org/fees) rise as counted by 3%", false]);
});

test("a line with its name moves where it stands now, in another box or on another slide, and one that stands twice is copied", async () => {
  const [fees, gate] = [FOLDER.lines(1).find((l) => l.includes("Fees rise")) ?? "", FOLDER.lines(3).find((l) => l.includes(GATE)) ?? ""];
  const before = (line: string, put: string): Lines => at(line, (l) => [put, l]);
  const moved = await FOLDER.saved({ 1: at("Fees rise", () => []), 3: at(GATE, (l) => [l, fees]) });
  expect([linesOf(moved, 1)[0], linesOf(moved, 3).slice(-2), moved.not]).toEqual(["    ◦ For boats over 8 m", ["  Counted at the gate", "  • Fees rise by 3%"], []]);
  const box = await FOLDER.saved({ 1: before("notes", gate), 3: at(GATE, () => []) });
  expect([box.slide(1).filter((l) => l.includes(GATE)).length, box.slide(3).filter((l) => l.includes(GATE)).length]).toEqual([1, 0]);
  const copy = await FOLDER.saved({ 1: before("notes", gate.replace("Counted at", "Counted twice at")) });
  expect([copy.slide(1).find((l) => l.includes("Counted")), copy.slide(3).find((l) => l.includes("Counted"))]).toEqual([bare(gate).replace("Counted", "Counted twice"), bare(gate)]);
});

test("lines typed anew without their names are those that stood there, and a name made up is left out", async () => {
  const file = withPart(HARBOUR, "/ppt/slides/slide1.xml", (xml) => xml.replace(/(<a:r><a:rPr[^>]*?)(\/>|>)((?:(?!<a:t>).)*<a:t>Fees rise)/u, '$1 spc="100"$2$3'));
  const folder = await deckFolder(file);
  const s = await folder.saved({ 1: (ls) => ls.map((l, k) => (k === 0 ? l : bare(l).replace("by 3%", "by 5%"))) });
  expect([s.did.length, linesOf(s, 1)[0], /spc="100"/u.test(xmlOf(s, 1))]).toEqual([1, "  • Fees rise by 5%", true]);
  const made = await folder.saved({ 1: at("Winter", (l) => [l, "  {zzz111} • And dues"]) });
  expect([linesOf(made, 1)[3], made.noted.length, made.not]).toEqual(["  • And dues", 1, []]);
});

test("a piece stays while words of it stand under where its line was, and while the one typed in its place is not written", async () => {
  const headless = await FOLDER.saved({ 1: at(/\} content/u, () => []) });
  expect([headless.same(FOLDER), headless.noted.length]).toEqual([true, 1]);
  const waits = await FOLDER.saved({ 3: at(GATE, () => "text box · x 1 y 6 w 7 h 0.6 · wibble: Counted twice at the gate") });
  expect([waits.same(FOLDER), waits.not.length]).toEqual([true, 2]);
  const gone = await FOLDER.saved({ 1: at(/\} content|Fees rise|over 8|Winter/u, () => []) });
  expect(gone.slide(1).some((l) => l.includes("Winter"))).toBe(false);
});

test("a new line has the size, the colour and the face that the lines beside it share, and none that they do not", async () => {
  const look = { size: 18, color: { rgb: "C00000" }, font: "Georgia" };
  const file = deckOf([{ layout: "Title and Content", pieces: [title("Dues"), content([[{ text: "Gigs", ...look, bold: true }, { text: " pay ten", ...look }], [{ text: "Yawls pay more", ...look }]])] }]);
  const s = await (await deckFolder(file)).saved({ 1: at("Yawls", (l) => [l, "  • Skiffs pay two"]) });
  const run = /<a:r>(?:(?!<a:r>).)*<a:t>Skiffs pay two/su.exec(xmlOf(s, 1))?.[0] ?? "";
  expect([/sz="1800"/u, /C00000/u, /typeface="Georgia"/u, / b="1"/u].map((r) => r.test(run))).toEqual([true, true, true, false]);
});

test("notes are typed under their line, on a slide that has none too", async () => {
  const s = await FOLDER.saved({ 1: at("Thank the crew", (l) => [l.replace("crew", "guests"), "  Then stop."]), 3: (ls) => [...ls, "  Say how many came."] });
  expect([s.slide(1).slice(-3), s.slide(3).at(-1), s.not]).toEqual([["  Say why the fees rise.", "  Thank the guests.", "  Then stop."], "  Say how many came.", []]);
  expect([...partsOf(s.file).keys()].filter((p) => /notesSlides\/notesSlide\d/u.test(p))).toHaveLength(2);
});

test("words of a script that runs from the right do so in the file, and a face is that of the letters of every script in them", async () => {
  const s = await FOLDER.saved({ 1: at("Fees rise", (l) => l.replace("Fees rise by 3%", "הדמים עולים")), 3: at(GATE, (l) => l.replace(GATE, "渡船 at the gate")) });
  expect([linesOf(s, 1)[0], s.not]).toEqual(["  • הדמים עולים", []]);
  expect(xmlOf(s, 1)).toMatch(/<a:pPr [^>]*rtl="1"[^>]*\/?>(?:(?!<a:p>).)*הדמים/su);
  expect(xmlOf(s, 1)).toMatch(/lang="he-IL"/u);
  const faced = await s.saved({ 3: at("渡船", (l) => l.replace(": 渡", " · font Yu Gothic: 渡")) });
  expect(xmlOf(faced, 3)).toMatch(/<a:ea typeface="Yu Gothic"/u);
});

test("a line of ⚑ is advice: typed, changed or deleted it writes nothing", async () => {
  const folder = await deckFolder(deckOf([{ layout: "Title Only", pieces: [title("Berths"), textBox("Low", 7.2, "Ask at the gate")] }]), { made: true });
  expect(folder.flags(1).length).toBeGreaterThan(0);
  for (const typed of [at("⚑", () => []), at("⚑", (l) => l.replace("⚑", "⚑ not")), at("Berths", (l) => [l, "  ⚑ a word of mine"])] as const) {
    const s = await folder.saved({ 1: typed });
    expect([s.same(folder), s.not]).toEqual([true, []]);
  }
});

test("a look typed as a Word file's folder has it is not written on a slide, brackets that are words are, and four stars that mark nothing go", async () => {
  const typed = async (to: string): Promise<SavedFolder> => FOLDER.saved({ 1: at("Fees rise", (l) => l.replace("Fees rise", to)) });
  for (const look of ["[Fees]{colour 808080} rise", "[bold 40 pt] Fees rise", "[centered · size 14] Fees rise"]) {
    const s = await typed(look);
    expect([look, s.not.length, s.same(FOLDER)]).toEqual([look, 1, true]);
  }
  for (const [words, stand] of [["[3] Fees rise", "[3] Fees rise"], ["[north gate] Fees rise", "[north gate] Fees rise"], ["\\[bold] Fees rise", "[bold] Fees rise"], ["Fees \\[gate]\\{colour 808080} rise", "Fees [gate]{colour 808080} rise"], ["Fees rise****", "Fees rise"]] as const) {
    const s = await typed(words);
    expect([words, s.not, s.slide(1).some((l) => l.includes(`${stand} by 3%`))]).toEqual([words, [], true]);
  }
});

test("a line whose facts the file cannot give back as they are typed is not written: the file is as it was, the line as typed", async () => {
  const s = await FOLDER.saved({ 1: at(/\} title/u, (l) => l.replace(" · fits", " · text 1 pt")) });
  expect([s.same(FOLDER), s.did, [...s.left.values()].some((text) => /\} title .* · text 1 pt/u.test(text))]).toEqual([true, [], true]);
});

test("a name with one sign off is the line it names, which is written with its new words", async () => {
  const name = FOLDER.anchor(1, "Fees rise");
  const off = `${name.slice(0, -2)}${name.endsWith("q}") ? "w" : "q"}}`;
  // Among the last ones and with other words, so that only its name says which line it was.
  const line = `  ${off} • Dues go up in May`;
  const s = await FOLDER.saved({ 1: (ls) => at("Winter", (l) => [l, line])(at("Fees rise", () => [])(ls)) });
  expect([s.not, s.anchor(1, "Dues go up"), s.slide(1).length, s.noted.length]).toEqual([[], name, FOLDER.slide(1).length, 1]);
});
