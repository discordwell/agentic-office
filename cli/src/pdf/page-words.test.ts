// The words of a page changed, added and taken out in its file of the folder, each printed in the look of those round it.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { everything, reading, texts } from "@agentic-office/calls/pdf/testing/calls";
import { pdfiumEngine, pdfiumHere } from "@agentic-office/runtime/pdf";
import { Bytes, tablesOf } from "@agentic-office/service/core/pdf/face";
import { arrayOf, dictOf, nameOf, numOf, refOf, type PdfValue } from "@agentic-office/service/core/pdf/objects";
import { at, catalogOf, openPdf, resolve } from "@agentic-office/service/core/pdf/read";
import { afterEach, expect, test } from "vitest";
import { runAo } from "../cli.ts";
import { drawnPdf, rule, words } from "../testing/drawn-pdf.ts";
import { cutFontPdf } from "../testing/cut-font-pdf.ts";
import { removeCopies, written } from "../testing/files.ts";
import { madeFont } from "../testing/made-font.ts";
import { textPdf } from "../testing/page-files.ts";
import { objectWith } from "./testing/folder.ts";
import { linesMade, printedText, printedWords, wordAt } from "../testing/printed-words.ts";

afterEach(removeCopies);

const change = (from: string, to: string) => (lines: string[]): string[] => lines.map((l) => l.replace(from, () => to));
const after = (line: string, ...fresh: string[]) => (lines: string[]): string[] => lines.flatMap((l) => (l.startsWith(line) ? [l, ...fresh] : [l]));
/** Each word but these with its place. */
const others = async (file: string, ...but: string[]): Promise<string[]> => (await printedWords(file)).filter((w) => !but.includes(w.text)).map((w) => `${w.text} ${w.x0} ${w.y} ${w.font} ${w.size}`);

test("a figure that is changed keeps the right side of its column, a word closes up its line, and nothing else of the page moves", async () => {
  const wide = (s: string): number => [...s].reduce((n, c) => n + (c === "." ? 2.78 : 5.56), 0);
  const prices = [["Corner pitch", "120.00"], ["Middle pitch", "85.00"], ["Table alone", "7.50"]] as const;
  const file = written("Fair.pdf", drawnPdf([[...prices.flatMap(([name, price], k) => [words(72, 100 + 20 * k, name), words(400 - wide(price), 100 + 20 * k, price), rule(72, 106 + 20 * k, 400, 106 + 20 * k)]), words(72, 300, "The fair opens on 18 March at noon."), words(72, 314, "Bring a chair and a coat."), words(400, 300, "Gate 2")]]));
  const [was, rest] = [await wordAt(file, "120.00"), await others(file, "120.00", "18", "March", "2", "May", "at", "noon.")];
  const save = await linesMade(file, (l) => change("18 March", "2 May")(change("120.00", "95.50")(l)));
  expect(save.exit).toBe(0);
  expect(await wordAt(file, "95.50")).toMatchObject({ x1: expect.closeTo(was.x1, 0), y: was.y, font: "Helvetica", size: 10 });
  expect([await others(file, "95.50", "2", "May", "at", "noon."), (await texts(new Uint8Array(readFileSync(file)))).some((t) => t.startsWith("The fair opens on 2 May at noon."))]).toEqual([rest, true]);
  expect((await wordAt(file, "at")).x0 - (await wordAt(file, "May")).x1).toBeLessThan(4);
});

test("a new line is printed under the one it follows in its look, wrapped at the page's text, or where and as its braces say, and not over other words", async () => {
  const text = ["The yard opened early in April and closed late in September, and all", "the machines but two came back on the day they were due."];
  const file = written("Yard.pdf", drawnPdf([[...text.map((l, k) => words(72, 100 + 14 * k, l, "F 11")), words(72, 400, "Gate 2", "B 14")]]));
  const save = await linesMade(file, (l) => [...after("The yard opened", "Bring a chair and a coat for the evening, and a lamp for the way home, as there is none on the road.")(l), "{60% down, 20% across, 14 pt, red} Not on Sundays.", "{12.5% down, 20% across} Over the text."]);
  const [first, last, own] = [await wordAt(file, "Bring"), await wordAt(file, "road."), await wordAt(file, "Sundays.")];
  expect([first, last]).toMatchObject([{ x0: 72, font: "Helvetica", size: 11, colour: "#000000" }, { font: "Helvetica", size: 11 }]);
  expect([first.y > 114 && first.y < 150, last.y - first.y, Math.max(...(await printedWords(file)).map((w) => w.x1)) <= 540]).toEqual([true, 14, true]);
  expect([own, (await wordAt(file, "Not")).x0]).toMatchObject([{ y: 487.5, size: 14, colour: "#c00000" }, expect.closeTo(122, 0)]);
  expect([save.exit, save.text]).toEqual([1, expect.stringMatching(/it would stand on "The yard opened.*write `\{\d+% down\} Over the text\.`/u)]);
});

const text = (x: number, y: number, said: string, size = 12): string => words(x, 792 - y, said, `F ${size}`);
/** Three pages: a contents list with a link and a bookmark for each entry, over a line; a table in rules and a list; and a third. */
const contents = (): string => {
  const entry = (y: number, title: string, x: number, n: number): string => [text(72, y, title), text(x, y, ".".repeat(Math.floor((531 - x) / 3.336))), text(533.3, y, String(n))].join("\n");
  const row = (y: number, name: string, days: string, hire: string): string => [text(80, y, name), text(200, y, days), text(340 - 6.672 * hire.length, y, hire), rule(72, 798 - y, 400, 798 - y)].join("\n");
  const link = (y: number, page: number): string => `<< /Type /Annot /Subtype /Link /Border [0 0 0] /Rect [72 ${y - 3} 540 ${y + 10}] /Dest [${page} 0 R /XYZ 0 792 0] >>`;
  const draw = (ops: readonly string[]): string => ops.join("\n").replace(/\/F /gu, "/F1 ");
  return written("Yard.pdf", textPdf([
    { lines: [], draw: draw([text(72, 700, "In this paper", 18), entry(660, "The season in short", 180, 2), entry(640, "Money", 110, 3), text(72, 560, "The yard opened on 4 April.")]), keys: " /Annots [10 0 R 11 0 R]" },
    { lines: [], draw: draw([text(72, 700, "The season in short", 18), row(660, "Low tandem", "41", "820"), row(640, "Racing pair", "8", "1540"), row(620, "Trailer", "162", "310"), ...["Four more child seats", "New locks", "Oil"].flatMap((t, k) => [`BT /F 12 Tf 80 ${500 - 20 * k} Td (\\225) Tj ET`, text(96, 500 - 20 * k, t)])]) },
    { lines: [], draw: draw([text(72, 700, "Money", 18)]) },
  ], " /Outlines 12 0 R", [link(660, 4), link(640, 5), "<< /Type /Outlines /First 13 0 R /Last 14 0 R /Count 2 >>", "<< /Title (The season in short) /Parent 12 0 R /Dest [4 0 R /XYZ 0 792 0] /Next 14 0 R >>", "<< /Title (Money) /Parent 12 0 R /Dest [5 0 R /XYZ 0 792 0] /Prev 13 0 R >>"]));
};
/** The lines a page prints from one height to another, each its words, a run of dots as one. */
const printed = async (file: string, page: number, from: number, to: number): Promise<string[]> => {
  const all = (await printedWords(file, page)).filter((w) => w.y >= from && w.y <= to);
  return [...new Set(all.map((w) => w.y))].sort((a, b) => a - b).map((y) => all.filter((w) => w.y === y).sort((a, b) => a.x0 - b.x0).map((w) => w.text.replace(/\.{9,}/u, "…")).join(" "));
};

test("a new line between two of a contents list, a table or a list is one as they are, with its dots, number, link and bookmark, its columns and rule, or its mark, and what is under it goes down", async () => {
  const file = contents();
  const save = await linesMade(file, after("The season", "A word from the chair | 3"));
  expect([save.exit, await printed(file, 1, 125, 260)]).toEqual([0, ["The season in short … 2", "A word from the chair … 3", "Money … 3", "The yard opened on 4 April."]]);
  const [entry, moved] = [(await printedWords(file)).filter((w) => w.text === "3"), await wordAt(file, "opened")];
  expect([entry[0]?.x1, moved.y]).toEqual([entry[1]?.x1, 252]);
  const { links, outline } = (await reading(new Uint8Array(readFileSync(file)))).facts;
  expect([links?.map((l) => ("page" in l.to ? l.to.page : 0)).sort(), outline?.map((o) => o.title)]).toEqual([[2, 3, 3], ["The season in short", "A word from the chair", "Money"]]);
  await linesMade(file, (l) => change("8 | 1540 · ", "8 | 1540 · Long john | 12 | 95 · ")(after("• Four", "A second stand")(l)), "pages/02.md");
  expect(await printed(file, 2, 100, 400)).toEqual(["Low tandem 41 820", "Racing pair 8 1540", "Long john 12 95", "Trailer 162 310", "• Four more child seats", "• New locks", "• A second stand", "• Oil"]);
  const [hire, above] = [await wordAt(file, "95", 2), await wordAt(file, "820", 2)];
  expect([hire.x1, (await wordAt(file, "Long", 2)).x0]).toEqual([above.x1, 80]);
});

test("a page put in has the lines that run at the head and foot of the others with its own number, theirs are counted on, and its words are in their look", async () => {
  const body = (title: string): string[] => [words(72, 120, title, "B 18"), words(72, 150, "The yard opened early in April and closed late in September, and all", "F 11"), words(72, 166, "the machines but two came back on the day they were due.", "F 11")];
  // Drawn as any words, and marked as a word processor marks what runs in the margins.
  const marked = (ops: string, edge: string): string => `/Artifact <</Type /Pagination /Subtype /${edge}>> BDC ${ops} EMC`;
  const report = async (mark: typeof marked): Promise<string> => {
    const running = (n: number): string[] => [mark(words(72, 40, "Tandem yard", "I 9"), "Header"), mark(words(496, 760, `Page ${n} of 3`, "F 9"), "Footer")];
    const file = written("Report.pdf", drawnPdf(["Machines", "Repairs", "Money"].map((t, k) => [...body(t), ...running(k + 1)])));
    const save = await linesMade(file, (l) => l.flatMap((x) => (/^\{\w+\} page 1 /u.test(x) ? [x, "new page"] : [x])), "page-order.md");
    const margins = async (page: number): Promise<string> => (await printedWords(file, page)).filter((w) => w.y < 60 || w.y > 740).map((w) => w.text).join(" ");
    expect([save.exit, await Promise.all([1, 2, 3, 4].map(margins))]).toEqual([0, [1, 2, 3, 4].map((n) => `Tandem yard Page ${n} of 4`)]);
    return file;
  };
  await report(marked);
  const file = await report((ops) => ops);
  await linesMade(file, (l) => [...l, "# A letter", "Dear members, come to the yard."], "pages/02.md");
  expect([await wordAt(file, "letter", 2), await wordAt(file, "Dear", 2)]).toMatchObject([{ y: 120, font: "Helvetica-Bold", size: 18 }, { font: "Helvetica", size: 11, y: 150 }]);
});

test("a new line on a page that is tagged is in the file's tags beside the line it follows", async () => {
  const said = (mark: string, y: number, line: string): string => `${mark} BDC BT /F1 11 Tf 72 ${y} Td (${line}) Tj ET EMC`;
  const element = (type: string, parent: number, kids: string): string => `<< /Type /StructElem /S /${type} /P ${parent} 0 R /Pg 3 0 R /K ${kids} >>`;
  const file = written("Reeds.pdf", textPdf([{ lines: [], draw: [said("/P << /MCID 1 >>", 560, "The sluice was shut."), said("/P << /MCID 0 >>", 690, "They were counted in the second week.")].join("\n"), keys: " /StructParents 0" }], " /MarkInfo << /Marked true >> /StructTreeRoot 6 0 R", [
    "<< /Type /StructTreeRoot /K 7 0 R /ParentTree << /Nums [0 [8 0 R 9 0 R]] >> /ParentTreeNextKey 1 >>",
    element("Document", 6, "[8 0 R 9 0 R]"),
    element("P", 7, "0"),
    element("P", 7, "1"),
  ]));
  await linesMade(file, after("They were", "Nine of them were new."));
  // The tags say the order the page is read in, whatever it draws first.
  const bytes = new Uint8Array(readFileSync(file));
  const kids = /\/K \[ ([^\]]*) \]/u.exec(objectWith(bytes, "/S /Document"))?.[1]?.split(" 0 R").map((n) => n.trim()).filter((n) => n !== "") ?? [];
  expect([kids.length, kids[0], kids[2]]).toEqual([3, "8", "9"]);
  const mark = /\/S \/P .*\/K \[ (\d+) \]/u.exec(objectWith(bytes, ` ${kids[1]} 0 obj`))?.[1];
  expect(everything(bytes)).toMatch(new RegExp(`/P <<\\s*/MCID ${mark}\\s*>>\\s*BDC[^]{0,120}Nine of them were new`, "u"));
});

test("after a page is put in, the save names what the contents list says of it and of the pages behind it, and entries typed on the new page have their dots and numbers at the text's right side", async () => {
  const file = contents();
  const put = await linesMade(file, (l) => l.flatMap((x) => (/^\{\w+\} page 1 /u.test(x) ? [x, "new page"] : [x])), "page-order.md");
  expect(put.text.split("\n").filter((l) => l.startsWith("The contents"))).toEqual([
    'The contents on page 1 still have the old page numbers: "The season in short" says 2 and is on page 3, "Money" says 3 and is on page 4. Write the new ones in pages/01.md.',
    "The contents on page 1 have no entry for page 2. To list it, write a line in pages/01.md over its first entry: `Its title | 2`.",
  ]);
  const save = await linesMade(file, (l) => [...l.filter((x) => x !== "(no text)"), "# Tables", "Boats for hire | 3", "Prices of the season | 13"], "pages/02.md");
  const [short, long, first] = [await wordAt(file, "3", 2), await wordAt(file, "13", 2), await wordAt(file, "Boats", 2)];
  expect([save.exit, short.y, short.x1, first.x0]).toEqual([0, first.y, long.x1, expect.closeTo(72, 0)]);
  const dots = (await printedWords(file, 2)).filter((w) => /^\.+$/u.test(w.text));
  const [upper = [], lower = []] = [short, long].map(({ y }) => dots.filter((d) => d.y === y).map((d) => d.x0));
  // The dots of one entry stand over those of the next.
  expect([long.x1 > 530 && long.x1 <= 541, upper.length > 10, lower.length > 10, lower.every((x) => upper.some((o) => Math.abs(o - x) < 0.2))]).toEqual([true, true, true, true]);
});

/** The first page's tags as nested brackets, each with its words, and "link" for a link's annotation that leads back to it. */
async function tagsOf(bytes: Uint8Array): Promise<string> {
  const pdf = await openPdf(bytes, pdfiumEngine(pdfiumHere()));
  if (!pdf.ok) throw new Error(pdf.refusal.reason);
  const { doc } = pdf;
  const drawn = Map.groupBy(await pdf.engine.chars(0), (c) => c.mcid);
  pdf.engine.close();
  const root = at(doc, catalogOf(doc), "StructTreeRoot");
  const nums = arrayOf(at(doc, at(doc, root, "ParentTree"), "Nums")) ?? [];
  const say = (v: PdfValue | null, of: string | null): string => {
    if (v === null) return "";
    if (v.t === "num") return (drawn.get(v.v) ?? []).map((c) => c.ch).join("").trim();
    const d = dictOf(resolve(doc, v));
    const kids = arrayOf(resolve(doc, v)) ?? arrayOf(at(doc, v, "K")) ?? [d?.get("K") ?? null];
    if (d === null) return kids.map((k) => say(k, of)).join(" ");
    if (nameOf(d.get("Type")) !== "OBJR") return `${nameOf(d.get("S")) ?? ""}(${kids.map((k) => say(k, refOf(v))).join(" ")})`;
    const key = numOf(at(doc, at(doc, v, "Obj"), "StructParent"));
    return refOf(nums[nums.findIndex((n, k) => k % 2 === 0 && numOf(n) === key) + 1]) === of ? "link" : "a link astray";
  };
  return say(at(doc, root, "K"), null);
}

test("a new entry, row or point on a page that is tagged is tagged as those round it are, with its link, its cells or its mark", async () => {
  const f11 = (x: number, y: number, said: string): string => `BT /F1 11 Tf ${x} ${y} Td (${said}) Tj ET`;
  // Each element with its parent and what it holds: the words it marks, elements by their places here, a link by its page.
  const elements: readonly (readonly [type: string, over: number, holds: readonly (string | number | readonly [link: number])[]])[] = [
    ["Document", -1, [1, 6, 13]],
    ["TOC", 0, [2, 4]], ["TOCI", 1, [3]], ["Link", 2, [f11(72, 700, "The season"), f11(533.9, 700, "2"), [2]]], ["TOCI", 1, [5]], ["Link", 4, [f11(72, 680, "Money"), f11(533.9, 680, "3"), [3]]],
    ["Table", 0, [7, 10]], ["TR", 6, [8, 9]], ["TD", 7, [f11(72, 600, "Low tandem")]], ["TD", 7, [f11(300, 600, "41")]], ["TR", 6, [11, 12]], ["TD", 10, [f11(72, 580, "Racing pair")]], ["TD", 10, [f11(300, 580, "18")]],
    ["L", 0, [14, 17]], ["LI", 13, [15, 16]], ["Lbl", 14, [f11(72, 500, "\\225")]], ["LBody", 14, [f11(90, 500, "Four more seats")]], ["LI", 13, [18, 19]], ["Lbl", 17, [f11(72, 480, "\\225")]], ["LBody", 17, [f11(90, 480, "New locks")]],
  ];
  const [marks, parents]: [string[], number[]] = [[], []];
  const at0 = 13;
  const kid = (own: number) => (h: string | number | readonly [link: number]): string => {
    if (typeof h === "number") return `${at0 + h} 0 R`;
    if (typeof h !== "string") return `<< /Type /OBJR /Obj ${8 + h[0]} 0 R >>`;
    parents.push(at0 + own);
    return String(marks.push(`/${elements[own]?.[0]} << /MCID ${marks.length} >> BDC ${h} EMC`) - 1);
  };
  const tree = elements.map(([type, over, holds], own) => `<< /Type /StructElem /S /${type} /P ${over < 0 ? 12 : at0 + over} 0 R /Pg 3 0 R /K [${holds.map(kid(own)).join(" ")}] >>`);
  const dots = (x: number, y: number): string => `/Artifact BMC ${f11(x, y, ".".repeat(Math.floor((530 - x) / 3.058)))} EMC`;
  const link = (y: number, page: number, key: number): string => `<< /Type /Annot /Subtype /Link /Rect [72 ${y - 3} 540 ${y + 9}] /Dest [${page} 0 R /XYZ 0 792 0] /StructParent ${key} >>`;
  const file = written("Yard.pdf", textPdf([{ lines: [], draw: [...marks, dots(130, 700), dots(112, 680)].join("\n"), keys: " /StructParents 0 /Annots [10 0 R 11 0 R]" }, { lines: [], draw: f11(72, 700, "The season") }, { lines: [], draw: f11(72, 700, "Money") }], " /MarkInfo << /Marked true >> /StructTreeRoot 12 0 R", [
    link(700, 4, 1), link(680, 5, 2),
    `<< /Type /StructTreeRoot /K 13 0 R /ParentTree << /Nums [0 [${parents.map((p) => `${p} 0 R`).join(" ")}] 1 16 0 R 2 18 0 R] >> /ParentTreeNextKey 3 >>`,
    ...tree,
  ]));
  expect((await linesMade(file, (l) => after("• Four", "• A lamp")(after("The season", "Machines | 3")(change("41 · ", "41 · Child seat | 7 · ")(l))))).exit).toBe(0);
  expect(await tagsOf(new Uint8Array(readFileSync(file)))).toBe(
    "Document(TOC(TOCI(Link(The season 2 link)) TOCI(Link(Machines 3 link)) TOCI(Link(Money 3 link))) Table(TR(TD(Low tandem) TD(41)) TR(TD(Child seat) TD(7)) TR(TD(Racing pair) TD(18))) L(LI(Lbl(•) LBody(Four more seats)) LI(Lbl(•) LBody(A lamp)) LI(Lbl(•) LBody(New locks))))",
  );
});

test("a word with a letter that the page's typeface lacks is set whole in the same one where the folder has it, else in one that every reader has, which the save says", async () => {
  const file = written("Yard notice.pdf", drawnPdf([[words(72, 60, "Tandem yard", "B 20")]]));
  const [own, none] = [join(dirname(file), "Stall Gothic.otf"), join(dirname(file), "none")];
  const [bare, there] = [{ HOME: none, XDG_DATA_HOME: none, XDG_DATA_DIRS: none }, madeFont({ family: "Stall Gothic", letters: "TheyardclosonSptmb247Ocr", outlines: "truetype", spare: 0 })];
  writeFileSync(own, there);
  // The file holds the letters of this line alone.
  await linesMade(file, (l) => [...l, '{"Stall Gothic", 12 pt} The yard closes on 27 September']);
  const now = new Uint8Array(readFileSync(file));
  // The part of the typeface in it has each table under its tag, at its place: no reader draws a letter otherwise.
  const font = new Bytes(Uint8Array.from(/\0\u0001\0\0\0\u0006[^]*/u.exec(everything(now))?.[0] ?? "", (c) => c.charCodeAt(0)));
  const tables = tablesOf(font, 0);
  const [at, glyphs] = [(tag: string): number => tables.get(tag)?.at ?? NaN, new Set("The yard closes on 27 September").size + 1];
  expect([[...tables.keys()], font.u32(at("head") + 12), font.u16(at("maxp") + 4), font.u32(at("loca") + 4 * glyphs)]).toEqual([["glyf", "head", "hhea", "hmtx", "loca", "maxp"], 0x5f0f3cf5, glyphs, tables.get("glyf")?.length]);
  const same = await linesMade(file, change("27 September", "4 October"));
  expect([same.exit, await printedText(file), (await wordAt(file, "October")).font.slice(7), same.text.includes("Helvetica")]).toEqual([0, "Tandem yard The yard closes on 4 October", (await wordAt(file, "closes")).font.slice(7), false]);
  writeFileSync(file, now);
  rmSync(own);
  const other = await linesMade(file, change("27 September", "4 October"), "pages/01.md", bare);
  expect([await printedText(file), await wordAt(file, "October"), other.text]).toEqual(["Tandem yard The yard closes on 4 October", expect.objectContaining({ font: "Helvetica", size: 12 }), expect.stringMatching(/"4" and "October" are set in Helvetica, as the part of Stall ?Gothic in the file holds no "4" and "O"/u)]);
});

test("letters that only some readers would show are told, and are printed for every reader in a typeface from the file's folder, which a line asks for by its name", async () => {
  const lines = ["目录", "第一章"];
  const file = written("Stall.pdf", cutFontPdf(lines, 40));
  expect((await runAo(["look", file], {})).text).toMatch(/Page 1: "目录" and "第一章" are drawn here, but are blank or other letters in some readers/u);
  writeFileSync(join(dirname(file), "Yard Gothic.otf"), madeFont({ family: "Yard Gothic", letters: lines.join(""), outlines: "cff" }));
  await linesMade(file, (l) => l.filter((x) => !lines.some((w) => x.includes(w))));
  expect((await linesMade(file, (l) => [...l, ...lines.map((w) => `{"Yard Gothic"} ${w}`)])).exit).toBe(0);
  expect([await printedText(file), (await runAo(["look", file], {})).text.includes("some readers")]).toEqual(["Tandem yard 目录 第一章", false]);
});
