// The pages of a Word file made from a PDF: their paper, margins, sections, columns, headers and footers; and what of the
// PDF's pages the file does not hold, or holds as words, which the answer says.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { pdf, stream, textField } from "@agentic-office/calls/pdf/testing/pdf";
import { reading } from "@agentic-office/calls/testing/calls";
import { partOf } from "@agentic-office/calls/testing/word";
import { lostSaid, lostWords } from "@agentic-office/service/ao/word-from-pdf";
import { afterEach, expect, test } from "vitest";
import { runAo } from "./cli.ts";
import { fromRight, inAny, picture, rule, turned, widthInAny, words } from "./testing/drawn-pdf.ts";
import { removeFolders } from "./testing/page-files.ts";
import { headsIn, text, wordFile, wordOf } from "./pdf/testing/made.ts";

afterEach(removeFolders);

const SAID = ["the first of the boats was out before the mist had gone from the water", "nobody had slept well and the oars were left where they had been put down", "it was the kind of morning when the far bank is only a line of grey", "two of them went up to the road to see whether the cart had come", "the bread was still warm and they ate it standing in the doorway"];
/** A page's text from `down`: `n` paragraphs of two lines, none alike on any two pages. */
const days = (page: number, down: number, n: number): string[] =>
  Array.from({ length: n }, (_, k) => text(down + 40 * k, `Day ${10 * page + k}: ${SAID[(page + k) % SAID.length]},`, "as the book tells it on the leaf for that day.")).flat();
const small = (x: number, down: number, said: string): string => words(x, down, said, "F 8");

test("what a PDF repeats at the head and foot of its pages is the Word file's header and footer, its page numbers fields; the first page, the even ones and a chapter have their own", async () => {
  const report = [1, 2, 3, 4].map((p) => [...(p === 1 ? [words(72, 90, "The landing in winter", "B 20"), ...days(p, 130, 8)] : [small(72, 40, "The landing in winter"), small(490, 40, "Second draft"), rule(72, 46, 540, 46), ...days(p, 90, p === 4 ? 3 : 14)]), small(72, 760, "Kept by those who row"), small(500, 760, `Page ${p} of 4`)]);
  const made = await wordOf(report);
  expect(headsIn(made)).toEqual(["1 default head: The landing in winter ⇥ Second draft", "1 default foot: Kept by those who row ⇥ Page <PAGE 1> of <NUMPAGES 4>", "1 first foot: Kept by those who row ⇥ Page <PAGE 1> of <NUMPAGES 4>"]);
  expect(made.lines.filter((l) => /landing|draft|Kept|Page/u.test(l))).toEqual(["Title: The landing in winter"]);
  const book = [1, 2, 3, 4, 5, 6].map((p) => [...(p % 2 === 0 ? [small(72, 40, "Quillet"), small(72, 760, String(p))] : [small(515, 40, "Tides"), small(535, 760, String(p))]), ...days(p, 90, 14)]);
  expect(headsIn(await wordOf(book))).toEqual(["1 default head: Tides", "1 default foot: <PAGE 1>", "1 even head: Quillet", "1 even foot: <PAGE 2>"]);
  const chapter = (first: number, name: string): string[][] => [0, 1, 2].map((k) => [k === 0 ? words(72, 90, name, "B 16") : small(72, 40, name), ...days(first + k, k === 0 ? 120 : 90, k === 2 ? 4 : 13), small(303, 760, String(first + k))]);
  const chapters = await wordOf([...chapter(1, "Of the north bank"), ...chapter(4, "Of the mill pool")]);
  expect([headsIn(chapters).filter((l) => l.includes("head")), chapters.lines.filter((l) => l.startsWith("=="))]).toEqual([["1 default head: Of the north bank", "2 default head: Of the mill pool"], ["== next page"]]);
});

test("pages count as the PDF's do: from 0 under a cover with no number, in roman numerals first and then from 1; a count of pages that is not the file's is typed", async () => {
  const cover = [words(72, 300, "The landing book", "B 24")];
  const counted = await wordOf([cover, ...[1, 2, 3].map((p) => [...days(p, 90, 14), small(296, 760, `${p} of 3`)])]);
  expect([headsIn(counted), counted.finish.heads[0]?.start]).toEqual([["1 default foot: <PAGE 1> of 3"], 0]);
  const roman = await wordOf([cover, [...days(2, 120, 4), small(303, 760, "ii")], [...days(3, 120, 4), small(303, 760, "iii")], ...[1, 2, 3, 4].map((p) => [...days(p + 3, 120, 13), small(303, 760, String(p))])]);
  expect(roman.finish.heads.map((s) => [s.roman, s.start])).toEqual([["lower", null], [null, 1]]);
});

test("a line near the edge of a page that is the page's own stays in the text: a bill's number and sum, a lesson's heading, a year, words three letters share; words up the side of every page are left out and told", async () => {
  const bill = (n: string, who: string, sum: string): string[] => [words(72, 60, `Bill ${n}`, "B 11"), ...text(110, `For the hire of the boat by ${who}, one day in May.`), ...text(690, "There will be soup.", "Come by the lower path."), ...text(740, `Owed in all: ${sum} euros`), turned(590, 500, 90, "Sheet QW 14, second printing", "F 7")];
  const bills = await wordOf([bill("1041", "the school", "1250.00"), bill("1048", "the rowers", "1560.00"), bill("1055", "the mill", "1870.00")]);
  const all = bills.lines.join("\n");
  for (const own of ["Bill 1041", "Bill 1055", "all: 1250.00 euros", "all: 1870.00 euros"]) expect(all).toContain(own);
  expect([all.match(/There will be soup\./gu)?.length, headsIn(bills), all.includes("QW 14"), bills.said.join("\n")]).toEqual([3, [], false, expect.stringContaining('"Sheet QW 14, second printing"')]);
  const lessons = await wordOf([1, 2, 3].map((n) => [words(72, 60, `Lesson ${n}`, "B 17"), ...text(100, SAID[n] ?? "")]));
  expect(lessons.lines.filter((l) => l.includes("Lesson"))).toEqual(["# Lesson 1", "# Lesson 2", "# Lesson 3"]);
  expect((await wordOf([[words(72, 72, "2031", "B 22"), ...text(110, "The number of times the ferry crossed this year stands at the foot of the page."), ...text(740, "412")]])).lines.filter((l) => /\d\**$/u.test(l))).toEqual(["**2031**", "412"]);
});

/** Lines of 10 pt type, 12 pt apart, from `down` at `x`. */
const column = (x: number, down: number, ...lines: readonly string[]): string[] => lines.flatMap((l, k) => (l === "" ? [] : [words(x, down + 12 * k, l)]));

test("text in columns is read down each in turn, a paragraph that the end of a column cuts whole, in a section of as many columns; what crosses the page stands across it", async () => {
  const left = column(64, 130, "The lower path was under water for nine days in", "spring, and the boards by the second gate were", "carried as far as the mill before anyone could get", "to them.", "", "Nobody was hurt, yet the walkers who had asked", "for a place that week were sent round by the road,", "which is longer and has no shelter at all from the");
  // It starts higher than the first.
  const right = column(318, 118, "wind, and it was a cold week.", "", "The posts on the inside of the bend held well, but", "two of them lean and will have to be set again in", "summer, when the grass is cut and the ground is", "firm enough.", "", "Send word to the lock before the end of the week.");
  const m = await wordOf([[words(64, 90, "The path by the water", "B 20"), ...left, ...right]]);
  expect(m.lines).toEqual([
    "Title: The path by the water",
    "== goes on",
    "The lower path was under water for nine days in spring, and the boards by the second gate were carried as far as the mill before anyone could get to them.",
    "Nobody was hurt, yet the walkers who had asked for a place that week were sent round by the road, which is longer and has no shelter at all from the wind, and it was a cold week.",
    "The posts on the inside of the bend held well, but two of them lean and will have to be set again in summer, when the grass is cut and the ground is firm enough.",
    "Send word to the lock before the end of the week.",
    "== goes on",
  ]);
  expect([m.blocks.flatMap((b) => (b.k === "section" ? [b.setup.columns ?? 1] : [])), m.said.join("\n")]).toEqual([[1, 2], expect.stringContaining("set in two columns on page 1")]);
  // A narrow list close beside a few lines of text.
  const list = column(90, 100, "1. gloves to keep the wet", "out, and a coat to wash", "2. a good spade, its edge", "clean, and a pair of boots", "3. bread, as the shop by", "the bridge is closed now", "4. the key to the shed, if", "you were last to lock it up");
  const beside = column(214, 100, "The lower path was under", "water for nine days, and", "the boards are gone.");
  expect((await wordOf([[...list, ...beside]])).lines).toEqual([
    ...["gloves to keep the wet out, and a coat to wash", "a good spade, its edge clean, and a pair of boots", "bread, as the shop by the bridge is closed now", "the key to the shed, if you were last to lock it up"].map((item, k) => `(1) ${k + 1}. ${item}`),
    "The lower path was under water for nine days, and the boards are gone.",
    "== goes on",
  ]);
});

test("a page's paper and margins are the PDF's: the right margin where lines wrap, or the left one's where all are short, the bottom one not wider for a page that ends early; a turned page and one that starts a part are so", async () => {
  const margins = async (...pages: readonly (readonly string[])[]) => (await wordOf(pages)).setup.margins;
  const near = (n: number) => expect.toSatisfy((m: number) => Math.abs(m - n) <= 5);
  expect(await margins([...text(80, "What the boats cost", "and who paid for it"), words(72, 140, "Rope"), words(300, 140, "140.25")])).toMatchObject({ left: near(72), right: near(72) });
  expect((await margins(text(80, "The boat is washed on the slope before it is carried up,", "and turned over on the two beams that stand by the wall,", "so that nothing is left in it and the rain runs off it all", "through the winter. In spring it is turned back, and the"))).right).toBeGreaterThan(235);
  expect((await margins(text(80, ...Array.from({ length: 36 }, (_, k) => `Point ${k + 1}. The rope at this stage was changed and holds.`)), [words(72, 84, "What the crew should do", "B 15"), ...text(110, "Check the rope each day.")])).bottom).toEqual(near(72));
  const at = (y: number, said: string, keys = "") => ({ keys, text: [{ at: [72, y] as const, words: said, size: 12 }] });
  const turnedPage = await wordOf(pdf([at(84, "The hut rota runs from the first week."), at(84, "The wide page holds the rota for summer.", "/MediaBox [0 0 842 842]"), at(84, "The rota is kept on the board."), {}, at(84, "The hut is aired.")]));
  expect(turnedPage.lines).toEqual(["The hut rota runs from the first week.", "== next page", "The wide page holds the rota for summer.", "== next page", "The rota is kept on the board.", "The hut is aired."]);
  expect(turnedPage.said.join("\n")).toContain("Page 4 is blank: the Word file has no page for it.");
  const parts = await wordOf(["Winter pruning", "Spring blossom"].map((h, k) => [words(72, 80, h, "B 16"), ...text(110, `The trees are seen to on day ${k + 4}, one row after the other.`)]));
  expect(parts.blocks.map((b) => b.newPage === true)).toEqual([false, false, true, false]);
});

test("a page that is a picture of a page gives no words, which is said with the words it stood by; where no page has words nothing is made", async () => {
  const whole = picture(0, 0, 612, 792);
  const strips = Array.from({ length: 6 }, (_, k) => picture(0, 132 * k, 612, 132 * (k + 1)));
  const m = await wordOf([text(90, `${SAID[0]}.`), [whole], strips, text(90, `${SAID[1]}.`), [whole, ...text(300, "Seen by the warden, 4 May")]]);
  expect(m.lines).toEqual([`${SAID[0]}.`, `${SAID[1]}.`, "Seen by the warden, 4 May"]);
  expect(m.said.join("\n")).toMatch(/Pages 2 and 3 are pictures of pages \(scans\)[\s\S]*stood after "the mist had gone from the water"[\s\S]*Page 5 is a picture with a few words set over it/u);
  await expect(wordOf([[whole], [whole]])).rejects.toThrow(/Nothing was made\. To have its words, run a text recognition \(OCR\) tool/u);
  await expect(wordOf([[rule(72, 90, 300, 90)]])).rejects.toThrow("has no words on its one page");
});

test("what a form's fields and the boxes typed on a page hold are words where each stands, and a box to tick is a sign; a field with nothing in it is named", async () => {
  const form = pdf([{
    text: [{ at: [72, 60], words: "Ask for a berth", size: 16 }, { at: [72, 110], words: "Name:" }, { at: [72, 140], words: "Berth:" }, { at: [90, 176], words: "The fee is paid" }, { at: [90, 206], words: "The boat has a cover" }, { at: [72, 240], words: "Day:" }],
    on: [
      { box: [130, 98, 200, 16], keys: textField("who", "Odo Pelt") },
      { box: [130, 128, 200, 16], keys: "/Subtype /FreeText /Contents (Slip 14) /DA (/Helv 10 Tf 0 g) /F 4", look: "BT /F1 10 Tf 2 4 Td (Slip 14) Tj ET" },
      ...["Yes", "Off"].map((on, k) => ({ box: [72, 168 + 30 * k, 10, 10] as const, keys: `/Subtype /Widget /FT /Btn /T (tick${k}) /V /${on} /AS /${on} /F 4 /AP << /N << /Yes {o0} /Off {o0} >> >>` })),
      { box: [130, 228, 100, 16], keys: textField("Day") },
    ],
  }], { objects: [stream("/Type /XObject /Subtype /Form /BBox [0 0 10 10]", "0 0 10 10 re S")] });
  const m = await wordOf(form);
  expect(m.lines.map((l) => l.replace(/^\w+: (?=Ask)|^# /u, ""))).toEqual(["Ask for a berth", "Name: Odo Pelt", "Berth: Slip 14", "☒ The fee is paid", "☐ The boat has a cover", "Day:"]);
  expect(m.said.join("\n")).toMatch(/1 value and 2 boxes to tick[\s\S]*1 field with no value: "Day"/u);
});

test("words that the page does not show are left out and told by kind and page, and so are its notes, its attachments and its pictures", async () => {
  const m = await wordOf(pdf([{
    text: [{ at: [72, 90], words: "The gate is to be locked behind you when you leave the garden.", size: 12 }],
    drawn: ["1 1 1 rg BT /F1 12 Tf 72 720 Td (the draft only.) Tj ET 0 g", "BT 3 Tr /F1 12 Tf 72 700 Td (checked by the office.) Tj 0 Tr ET", "BT /F1 12 Tf 72 680 Td (The key is with Mr Teal.) Tj ET 70 676 200 16 re f", picture(72, 400, 200, 500, 842)].join("\n"),
    on: [{ box: [540, 90, 20, 20], keys: "/Subtype /Text /Contents (Ask first) /F 28" }],
  }], { catalog: "/Names << /EmbeddedFiles << /Names [(tally.csv) {o0}] >> >>", objects: ["<< /Type /Filespec /F (tally.csv) /UF (tally.csv) /EF << /F {o1} >> >>", stream("/Type /EmbeddedFile", "pots,12")] }));
  expect(m.lines).toEqual(["The gate is to be locked behind you when you leave the garden."]);
  expect(m.said.join("\n")).toMatch(/text under a box drawn over it on page 1 \(24 characters\), white text on page 1 \(15 characters\) and invisible text on page 1 \(22 characters\)/u);
  for (const said of ['Not in the Word file: the PDF\'s note (page 1) and its attachment "tally.csv"', "picture"]) expect(m.said.join("\n")).toContain(said);
});
test("Hebrew and Arabic are read as printed, numbers and other words among them the right way round, on a page of their own or among English; a table's first column is the one at the right", async () => {
  const page = [
    fromRight(540, 90, ["הישיבה נפתחה בשעה ", "18:30", " באולם הקטן, ואחריה נשב לקפה עם כל מי"]),
    fromRight(540, 104, ["שירצה להישאר (עד ", "45", " איש)."]),
    fromRight(540, 132, ["את הטופס של ", "Quoit Club", " יש להביא לפני ", "14", " במאי ", "2031", "."]),
  ];
  const rows = [["פריט", "כמות"], ["כיסא", "12"], ["שולחן", "1,250"]];
  const grid = [...rows.flatMap((r, k) => r.map((c, j) => fromRight(536 - 90 * j, 194 + 20 * k, [c]))), ...[180, 200, 220, 240].map((y) => rule(360, y, 540, y)), ...[360, 450, 540].map((x) => rule(x, 180, x, 240))];
  const hebrew = await wordOf([[...page, ...grid]]);
  expect([hebrew.lines, hebrew.finish.mirrored]).toEqual([["הישיבה נפתחה בשעה 18:30 באולם הקטן, ואחריה נשב לקפה עם כל מי שירצה להישאר (עד 45 איש).", "את הטופס של Quoit Club יש להביא לפני 14 במאי 2031.", ...rows.map((r) => `| ${r.join(" | ")} |`)], true]);
  const before = "The word for peace is ";
  const past = 72 + widthInAny(`${before}שלום`);
  const english = await wordOf([[inAny(72, 90, before), fromRight(past, 90, ["שלום"]), inAny(past, 90, " in one of them, said at the door."), fromRight(540, 140, ["يبدأ الاجتماع الساعة ", "18:30", " في القاعة (حتى ", "45", " شخصا)."]), inAny(72, 190, "Ask Odo Pelt for the rest of it.")]]);
  expect([english.lines, english.finish.mirrored]).toEqual([[`${before}שלום in one of them, said at the door.`, "يبدأ الاجتماع الساعة 18:30 في القاعة (حتى 45 شخصا).", "Ask Odo Pelt for the rest of it."], false]);
});

test("a word of the PDF that is neither in the finished file nor in the answer is named with its page, and so is one that stands in pieces", async () => {
  const { bytes } = await wordFile([text(90, "Counted on the first day: fro s t, 140 and hail."), text(90, "What is left goes to the shed.")]);
  const now = await wordOf([text(90, "Counted on the first day: frost, 152 and hail."), text(90, "What is left goes to the shed.", "Thyme")]);
  const lost = lostSaid(lostWords(now.count, bytes, []));
  expect(lost).toEqual([expect.stringMatching(/^Lost: 2 words of the PDF .* page 1 "152"; page 2 "Thyme"/u), expect.stringMatching(/^Parted by blanks: .* page 1 "fro s t,"/u)]);
});

test("the command makes the Word file whole: Word numbers its lists and counts its pages, a change to its text or its header is saved, and a file that is there is not written over", async () => {
  const step = (down: number, n: number, line: string): string[] => [words(72, down, `${n}.`, "F 11"), words(90, down, line, "F 11")];
  const sheet = (p: number): string[] => [small(72, 40, "The landing book"), small(303, 760, String(p)), ...days(p, 90, 12), ...step(600, 1, "Pack the bag."), ...step(614, 2, "Lock the shed.")];
  const { file, bytes, said } = await wordFile([sheet(1), sheet(2)]);
  expect([(await reading(bytes)).lines.filter((l) => /Pack|Lock/u.test(l.text)).map((l) => l.text), partOf(bytes).match(/<w:numPr>/gu)?.length]).toEqual([["- ⟨1.⟩ Pack the bag.", "- ⟨2.⟩ Lock the shed.", "- ⟨1.⟩ Pack the bag.", "- ⟨2.⟩ Lock the shed."], 4]);
  expect(said).toMatch(/^Kiln\.docx: made from Kiln\.pdf \(2 pages\): /u);
  const folder = (name: string): string => readFileSync(join(`${file}.ao`, name), "utf8");
  expect(folder("header-footer.md")).toMatch(/header\] The landing book[\s\S]*⟦field PAGE: "1"⟧/u);
  writeFileSync(join(`${file}.ao`, "header-footer.md"), folder("header-footer.md").replace("landing book", "landing diary"));
  writeFileSync(join(`${file}.ao`, "body.md"), folder("body.md").replace(/(- ⟨1\.⟩ Pack the bag\.\n)/u, "$1- Look at the sky.\n"));
  expect((await runAo(["save", file], { PATH: "" })).exit).toBe(0);
  expect([folder("body.md").match(/⟨\d\.⟩ [A-Z][^\n]*/gu)?.slice(0, 3), folder("header-footer.md")]).toEqual([["⟨1.⟩ Pack the bag.", "⟨2.⟩ Look at the sky.", "⟨3.⟩ Lock the shed."], expect.stringContaining("The landing diary")]);
  expect(await runAo(["new", file, "--from", file.replace(/docx$/u, "pdf")], { PATH: "" })).toMatchObject({ exit: 2, text: expect.stringContaining("is there already") });
});
