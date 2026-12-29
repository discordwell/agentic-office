// A deck's folder and the deck as a whole: its slides as files that are renamed, copied, deleted and written, and what
// deck.md, theme.md and master.md set for all of them.
import { expect, test } from "vitest";
import { pngOf } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage, savePackage, withoutParts } from "@agentic-office/service/core";
import { content, deckOf, harbour, partsOf, title, withPart } from "../testing/deck.ts";
import { deckFolder, type DeckFolder } from "../testing/deck-folder.ts";
import { deck, title as titled } from "../testing/decks.ts";
import { differing } from "../testing/edits.ts";

const HARBOUR = harbour();
const FOLDER = await deckFolder(HARBOUR);
const [ONE = "", , THREE = ""] = FOLDER.slides;
/** Each slide's title with its section, "hidden" where it is. */
const shown = (d: DeckFolder): string[] => d.lines("deck.md").flatMap((l) => /^slides\/.* · (.*)$/u.exec(l.replace(/ · \d+ ⚑$/u, ""))?.slice(1, 2) ?? []);
const heads = (d: DeckFolder): string[] => d.slides.map((_, k) => d.slide(k + 1)[0]?.replace(/^# slide \d+ · /u, "") ?? "");
const textOf = (d: DeckFolder, path: string): string => `${d.lines(path).join("\n")}\n`;
const typed = (from: string | RegExp, to: string) => (lines: string[]): string[] => lines.map((l) => l.replace(from, to));

test("a folder is laid out with the same names each time, and one that nobody changed writes no byte", async () => {
  const again = await deckFolder(harbour());
  for (const path of ["deck.md", "theme.md", "master.md", ...FOLDER.slides]) expect(again.lines(path)).toEqual(FOLDER.lines(path));
  const s = await FOLDER.saved({});
  expect([s.same(FOLDER), s.did, s.not]).toEqual([true, [], []]);
});

test("a save leaves the names of all lines it does not write, and the bytes of all parts", async () => {
  const s = await FOLDER.saved({ 1: typed("Fees rise by 3%", "Fees rise by 4%") });
  expect(differing(HARBOUR, s.file)).toEqual(["/ppt/slides/slide1.xml"]);
  expect(s.lines(1)).toEqual(FOLDER.lines(1).map((l) => l.replace("by 3%", "by 4%")));
  expect([s.lines(2), s.lines(3)]).toEqual([FOLDER.lines(2), FOLDER.lines(3)]);
});

test("the slides stand in the order of their files' names: one renamed moves, one deleted goes with its notes, one copied is another with its own words", async () => {
  const moved = await FOLDER.saved({ [ONE]: null, "slides/03a.md": textOf(FOLDER, ONE) });
  expect(shown(moved)).toEqual(["Fees by boat", "Visitors", "What changes"]);
  expect(moved.slide(3).slice(1)).toEqual(FOLDER.slide(1).slice(1));
  const gone = await FOLDER.saved({ [ONE]: null });
  expect([shown(gone), [...partsOf(gone.file).keys()].filter((p) => /notesSlide1|slides\/slide1/u.test(p))]).toEqual([["Fees by boat", "Visitors"], []]);
  const short = await deckFolder(withPart(harbour(), "/ppt/presentation.xml", (xml) => xml.replace(/(?=<p:extLst>|<p:defaultTextStyle>)/u, `<p:custShowLst><p:custShow name="Short" id="0"><p:sldLst>${[...xml.matchAll(/<p:sldId [^>]*(r:id="[^"]*")/gu)].map((m) => `<p:sld ${m[1] ?? ""}/>`).join("")}</p:sldLst></p:custShow></p:custShowLst>`)));
  expect((partsOf((await short.saved({ [ONE]: null })).file).get("/ppt/presentation.xml")?.match(/<p:sld r:id/gu) ?? []).length).toBe(2);
  const copied = await FOLDER.saved({ "slides/01a.md": textOf(FOLDER, ONE).replace("What changes", "What stays").replace("Thank the crew.", "Thank the guests.") });
  expect(shown(copied)).toEqual(["What changes", "What stays", "Fees by boat", "Visitors"]);
  expect([copied.slide(1), copied.slide(2).at(-1)]).toEqual([FOLDER.slide(1), "  Thank the guests."]);
});

test("a new file is a new slide where its name sorts, with a line for each place of its layout, its bullets and its notes", async () => {
  const text = '# slide · layout "Two Content"\ntitle: New berths\nleft:\n  • Ten in May\n    • Two for gigs\nright:\n  1. Ask\n  2. Pay\nnotes:\n  Say it slowly.\n';
  const s = await FOLDER.saved({ "slides/01a.md": text });
  expect([shown(s), s.not]).toEqual([["What changes", "New berths", "Fees by boat", "Visitors"], []]);
  expect(s.slide(2).map((l) => l.replace(/ · .*?(?=: |$)/u, ""))).toEqual(["# slide 2", "title", "  New berths", "left", "  • Ten in May", "    ◦ Two for gigs", "right", "  1. Ask", "  2. Pay", "notes:", "  Say it slowly."]);
  // With no layout named, the one that has the places its lines name; with a name none has, the slide waits as it is typed.
  expect(heads(await FOLDER.saved({ "slides/04.md": "# slide\ntitle: Ends\ncontent:\n  • Thanks\n" }))[3]).toContain('layout "Title and Content"');
  const wrong = await FOLDER.saved({ "slides/04.md": '# slide · layout "Titel"\ntitle: Ends\n' });
  expect([wrong.same(FOLDER), wrong.not.length, [...wrong.left.values()].some((t) => t.includes("title: Ends"))]).toEqual([true, 1, true]);
});

test("a deck of no slides takes its first from a file", async () => {
  const s = await (await deckFolder(deckOf([]))).saved({ "slides/01.md": '# slide · layout "Title Only"\ntitle: Opening\n' });
  expect(shown(s)).toEqual(["Opening"]);
});

test("a slide's first line hides it, gives it another layout with its words in the places there, and a section", async () => {
  const s = await FOLDER.saved({ 1: typed('"Title and Content"', '"Two Content"'), 2: typed(" · hidden", ""), 3: typed('"Counts"', '"Plan" · hidden') });
  expect([heads(s), s.not]).toEqual([['layout "Two Content" · section "Plan"', 'layout "Title Only" · section "Plan"', 'layout "Title Only" · section "Plan" · hidden · transition fade'], []]);
  expect(s.slide(1).map((l) => l.split(" · ")[0])).toEqual(["# slide 1", "title", "left", "  • Fees rise by 3%", "    ◦ For boats over 8 m", "  • Winter **storage** stays free", expect.stringContaining("right"), "notes:", "  Say why the fees rise.", "  Thank the crew."]);
});

test("a slide that loses its file's first line, or all its lines, stays, and two slides made one hold the lines of both", async () => {
  const headless = await FOLDER.saved({ 1: (ls) => ls.slice(1).map((l) => l.replace("by 3%", "by 4%")) });
  expect([shown(headless).length, headless.slide(1)[3]]).toEqual([3, "  • Fees rise by 4%"]);
  expect((await FOLDER.saved({ 3: () => [""] })).same(FOLDER)).toBe(true);
  const two = await deckFolder(deckOf(["Ann", "Bay"].map((t) => ({ layout: "Title and Content", pieces: [title(t), content([`${t} pays`, `${t} sails`])] }) as const)));
  const points = two.lines(2).filter((l) => l.includes("•"));
  const one = await two.saved({ 1: (ls) => ls.flatMap((l) => (l.includes("Ann sails") ? [l, ...points] : [l])), 2: null });
  expect([one.slides.length, one.slide(1).slice(3)]).toEqual([1, ["  • Ann pays", "  • Ann sails", "  • Bay pays", "  • Bay sails", "notes:"]]);
});

test("a section is renamed by its slides or in deck.md's list, and goes with its slides", async () => {
  const sections = (d: DeckFolder): string[] => d.lines("deck.md").filter((l) => l.startsWith("## "));
  expect(sections(await FOLDER.saved({ "deck.md": typed('## section "Plan"', '## section "Fees"') }))).toEqual(['## section "Fees"', '## section "Counts"']);
  expect(sections(await FOLDER.saved({ 1: typed('"Plan"', '"Fees"'), 2: typed('"Plan"', '"Fees"') }))).toEqual(['## section "Fees"', '## section "Counts"']);
  // A slide goes into the section it lands in, and one that no slide is in any more is gone.
  const among = await FOLDER.saved({ [THREE]: null, "slides/01a.md": textOf(FOLDER, THREE) });
  expect([sections(among), shown(among)]).toEqual([['## section "Plan"'], ["What changes", "Visitors", "Fees by boat"]]);
  // A section stands in one place: slides of it with another section's between them are not made.
  const apart = await FOLDER.saved({ 1: typed('"Plan"', '"Counts"') });
  expect([apart.not.length, apart.same(FOLDER)]).toEqual([1, true]);
});

test("deck.md sets the title, the author and the language, which every word is then marked in", async () => {
  const s = await FOLDER.saved({ "deck.md": (ls) => ls.map((l) => l.replace(/^title:.*/u, "title: The plan & fees").replace(/^author:.*/u, "author: Karl Wren").replace(/^language:.*/u, "language: en-GB")) });
  expect(s.lines("deck.md")).toEqual(expect.arrayContaining(["title: The plan & fees", "author: Karl Wren", "language: en-GB"]));
  const marked = [...partsOf(s.file)].flatMap(([p, xml]) => (/\/(?:slides|notesSlides|slideLayouts|slideMasters|charts)\/\w+\.xml$/u.test(p) ? [...xml.matchAll(/ lang="([^"]*)"/gu)].map((m) => m[1]) : []));
  expect(new Set(marked)).toEqual(new Set(["en-GB"]));
});

test("deck.md puts a footer and the number on every slide, in the deck's own places, and takes them off again", async () => {
  const deck = await deckFolder(deckOf([{ layout: "Title Slide", pieces: [] }, { layout: "Title Only", pieces: [title("Fees")] }, { layout: "Title Only", pieces: [title("Boats")] }]));
  const on = await deck.saved({ "deck.md": (ls) => ls.map((l) => l.replace(/^footer:.*/u, "footer: Harbour club").replace(/^slide numbers:.*/u, "slide numbers: on")) });
  const foot = (d: DeckFolder): string[] => d.slides.map((_, k) => d.slide(k + 1).filter((l) => /^(?:footer|slide number) /u.test(l)).map((l) => l.replace(/ · .*: /u, ": ")).join(", "));
  expect(foot(on)).toEqual(["", ...[2, 3].map(() => "footer: Harbour club, slide number: ⟦slide number⟧")]);
  expect(partsOf(on.file).get("/ppt/slides/slide2.xml")).toMatch(/<a:fld [^>]*type="slidenum"/u);
  // A slide added later has them too.
  const later = await on.saved({ "slides/04.md": '# slide · layout "Title Only"\ntitle: Dues\n' });
  expect(foot(later)[3]).toBe(foot(on)[1]);
  // The numbers go by deck.md, and a footer by its slide's own line.
  const off = await on.saved({ "deck.md": typed("slide numbers: on", "slide numbers: off"), 2: (ls) => ls.filter((l) => !l.startsWith("{") || !l.includes("footer")) });
  expect(foot(off)).toEqual(["", "", "footer: Harbour club"]);
});

test("another slide size moves the masters' places with it and leaves each piece on the slide", async () => {
  const s = await FOLDER.saved({ "deck.md": typed("13.33 × 7.50 in (16:9)", "10.00 × 7.50 in (4:3)") });
  expect(partsOf(s.file).get("/ppt/presentation.xml")).toContain('<p:sldSz cx="9144000" cy="6858000"');
  const right = s.slides.flatMap((_, k) => s.slide(k + 1).flatMap((l) => (/ x ([\d.]+) y [\d.]+ w ([\d.]+)/u.exec(l)?.slice(1, 3).map(Number) ?? [0]).reduce((a, b) => a + b, 0)));
  expect(Math.max(...right)).toBeLessThanOrEqual(10);
});

test("a colour changed on theme.md's line changes the theme, and each slide that names it", async () => {
  const s = await FOLDER.saved({ "theme.md": typed("accent1 1F4E79", "accent1 336699") });
  expect(differing(HARBOUR, s.file)).toEqual(["/ppt/theme/theme1.xml"]);
  expect(s.lines("theme.md").find((l) => l.startsWith("colours:"))).toContain("accent1 336699");
  expect((await FOLDER.saved({ "theme.md": typed("accent1 1F4E79", "accent1 blue") })).same(FOLDER)).toBe(true);
});

const LOGO = pngOf({ w: 60, h: 20, bands: ["C55A11"] });
const above = (...put: string[]) => (ls: string[]): string[] => ls.flatMap((l) => (l.startsWith("## ") ? [...put, "", l] : [l]));

test("a picture line in master.md puts one logo on every slide by the master alone, moves it, and takes it off with its line", async () => {
  const d = await deckFolder(HARBOUR, { pictures: { "logo.png": LOGO } });
  const line = "picture · x 11.70 y 0.10 w 1.20 h 0.40: logo.png";
  const s = await d.saved({ "master.md": above(line, "  alt: The club's flag") });
  const changed = differing(HARBOUR, s.file);
  expect([s.not, changed.filter((p) => p.startsWith("/ppt/slides/")), changed.filter((p) => p.includes("/media/")).length]).toEqual([[], [], 1]);
  const drawn = (x: DeckFolder): string[] => x.lines("master.md").filter((l) => /picture "|alt: The/u.test(l)).map((l) => l.trim().replace(/^\{\w+\} /u, ""));
  expect(drawn(s)).toEqual([expect.stringMatching(/^picture ".*" · x 11\.70 y 0\.10 w 1\.20 h 0\.40/u), "alt: The club's flag"]);
  expect(drawn(await s.saved({ "master.md": typed("x 11.70 y 0.10", "x 11.00 y 0.10") }))[0]).toContain("x 11.00 y 0.10 w 1.20 h 0.40");
  const off = await s.saved({ "master.md": (ls) => ls.filter((l) => !/picture "|alt: The/u.test(l)) });
  expect([drawn(off), [...partsOf(off.file).keys()].filter((p) => p.includes("/media/")).length]).toEqual([[], 1]);
  // One with no words for who cannot see it, or no file beside the deck, waits as it is typed.
  for (const put of [[line], [line.replace("logo", "flag"), "  alt: A flag"]]) expect((await d.saved({ "master.md": above(...put) })).same(FOLDER)).toBe(true);
});

test("words that a master or two layouts draw are one line in master.md, and new ones go wherever they stood", async () => {
  const stamp = '<p:sp><p:nvSpPr><p:cNvPr id="90" name="Year"/><p:cNvSpPr txBox="1"/><p:nvPr userDrawn="1"/></p:nvSpPr><p:spPr><a:xfrm><a:off x="914400" y="91440"/><a:ext cx="2743200" cy="365760"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-GB" b="1"/><a:t>Season 2026</a:t></a:r></a:p></p:txBody></p:sp></p:spTree>';
  const layouts = [...partsOf(HARBOUR)].filter(([p, xml]) => /slideLayouts\/\w+\.xml$/u.test(p) && /name="Title (?:Only|and Content)"/u.test(xml)).map(([p]) => p);
  const file = layouts.reduce((f, p) => withPart(f, p, (xml) => xml.replace("</p:spTree>", stamp)), HARBOUR);
  const d = await deckFolder(file);
  expect(d.lines("master.md").filter((l) => l.includes("Season 2026"))).toHaveLength(1);
  const s = await d.saved({ "master.md": typed("Season 2026", "Season 2027") });
  expect(differing(file, s.file)).toEqual(layouts.toSorted());
  for (const p of layouts) expect(partsOf(s.file).get(p)).toMatch(/ b="1"[^>]*>(?:<\/a:rPr>)?<a:t>Season 2027</u);
});

test("a file that is of no slide and a line nobody can set are named and change nothing", async () => {
  const s = await FOLDER.saved({ 2: typed("Fees by boat", "Fees by berth"), "deck.md": typed("3 slides", "4 slides") });
  expect([s.not.length, s.slide(2)[1]?.endsWith("Fees by berth"), s.lines("deck.md")[1]]).toEqual([1, true, FOLDER.lines("deck.md")[1]]);
});

test("two slides typed in one file are two, in their order", async () => {
  const s = await FOLDER.saved({ "slides/02a.md": '# slide · layout "Title Only"\ntitle: One more\n\n# slide · layout "Title and Content"\ntitle: Another\ncontent:\n  - Pay at the quay\n' });
  expect([s.not, shown(s), s.slide(4).at(-2)]).toEqual([[], ["What changes", "Fees by boat", "One more", "Another", "Visitors"], "  • Pay at the quay"]);
});

test("a place of its layout that a slide lacks is made by a line that names it, with the place and the look the layout gives", async () => {
  const d = await deckFolder(deckOf([{ layout: "Title and Content", pieces: [title("Words")] }, { layout: "Title and Content", pieces: [content(["One"])] }]));
  const s = await d.saved({ 1: (ls) => [...ls.slice(0, 2), "content:", "  - Pay at the quay", ...ls.slice(2)], 2: (ls) => [ls[0] ?? "", "title: Named", ...ls.slice(1)] });
  const place = (n: number, name: string): string | undefined => s.slide(n).find((l) => l.startsWith(name))?.split(" · fits")[0];
  expect([s.not, shown(s), s.slide(1).at(-2), place(1, "content")]).toEqual([[], ["Words", "Named"], "  • Pay at the quay", place(2, "content")]);
  expect(partsOf(s.file).get("/ppt/slides/slide1.xml")).toMatch(/<p:ph idx="1"\/><\/p:nvPr><\/p:nvSpPr><p:spPr\/>/u);
});

/** The deck as a program writes it that makes no page for notes. */
function withoutNotesPage(file: Uint8Array): Uint8Array {
  const cut = (d: Uint8Array, [part, what]: readonly [string, RegExp]): Uint8Array => withPart(d, part, (xml) => xml.replace(what, ""));
  const less = ([["/[Content_Types].xml", /<Override[^>]*notesMaster1\.xml[^>]*>/u], ["/ppt/presentation.xml", /<p:notesMasterIdLst>.*?<\/p:notesMasterIdLst>/su], ["/ppt/_rels/presentation.xml.rels", /<Relationship [^>]*notesMaster1\.xml[^>]*>/u]] as const).reduce(cut, file);
  const doc = openPackage(less, DEFAULT_LIMITS, ["presentation"]);
  const out = doc.ok ? withoutParts(doc.doc, ["/ppt/notesMasters/notesMaster1.xml", "/ppt/notesMasters/_rels/notesMaster1.xml.rels"]) : doc;
  if (!out.ok) throw new Error(out.refusal.detail);
  return savePackage(out.doc);
}

test("the first notes of a deck with no page for them get one, which all slides share and a later save keeps", async () => {
  const folder = await deckFolder(withoutNotesPage(deck([{ id: 256, shapes: titled("Ropes") }, { id: 257, shapes: titled("Tar") }])));
  const pages = (d: DeckFolder): string[] => [...partsOf(d.file).keys()].filter((p) => /notes(?:Master|Slide)\d+\.xml$/u.test(p));
  const first = await folder.saved({ 1: (ls) => [...ls, "  Greet the crew"], 2: (ls) => [...ls, "  Count the coils"] });
  const next = await first.saved({ 1: typed("Greet", "Thank") });
  expect([pages(folder), pages(first).length, pages(next)]).toEqual([[], 3, pages(first)]);
  expect([next.slide(1).at(-1), next.slide(2).at(-1), partsOf(next.file).get("/ppt/presentation.xml")?.match(/<p:notesMasterId /gu)?.length]).toEqual(["  Thank the crew", "  Count the coils", 1]);
});
