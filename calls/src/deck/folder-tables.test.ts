// A slide's table changed by its lines: rows and columns put in, taken out and moved, each cell with the look it should
// have, the facts on the table's own line, and what the pieces round it do.
import { expect, test } from "vitest";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { deckOf, partsOf, textBox, title } from "../testing/deck.ts";
import { rewritten } from "../testing/decks.ts";
import { bare, deckFolder, type DeckFolder } from "../testing/deck-folder.ts";

const table = (rows: readonly (readonly string[])[]): GPiece => ({ kind: "table", name: "Berths", box: box(1, 2, 9, rows.length / 2), rows });
const SLIDE = "/ppt/slides/slide1.xml";
const HEAD = ["Boat", "Berth", "State"];
const ROWS = [HEAD, ["Gig", "4", "Open"], ["Yawl", "9", "Shut"], ["Skiff", "2", "Open"]];
const FILE = deckOf([
  { layout: "Title Only", pieces: [title("Berths"), table(ROWS), textBox("Note", 5.2, "Ask at the gate")] },
  { layout: "Title Only", pieces: [title("Others"), table([HEAD, ["Cat", "1", "Open"]])] },
]);
const PLAIN = await deckFolder(FILE);
type Lines = (lines: string[]) => string[];
const at = (words: string, to: (line: string) => string | readonly string[]): Lines => (ls) => ls.flatMap((l) => (l.includes(words) ? to(l) : [l]));
/** A change of the table's own line. */
const ofTable = (to: (line: string) => string): Lines => (ls) => ls.map((l) => (/\} table /u.test(l) ? to(l) : l));
/** Each row's cells changed, by their place. */
const cells = (to: (cells: string[], row: number) => string[]): Lines => { let row = -1; return (ls) => ls.map((l) => (/^\s*\|/u.test(l) ? `  | ${to(l.trim().slice(1, -1).split("|").map((c) => c.trim()), (row += 1)).join(" | ")} |` : l)); };
const rowsOf = (d: DeckFolder, n = 1): string[] => d.slide(n).filter((l) => l.startsWith("  |"));
/** Each cell of a slide's table as the file has it: its words, its fill and its words' colour. */
const looks = (d: DeckFolder, n = 1): string[][] =>
  [...(partsOf(d.file).get(`/ppt/slides/slide${n}.xml`) ?? "").matchAll(/<a:tr .*?<\/a:tr>/gsu)].map((r) => [...r[0].matchAll(/<a:tc[ >].*?<\/a:tc>/gsu)].map((c) => {
    const [text = "", props = ""] = [c[0].replace(/<a:tcPr.*$/su, ""), /<a:tcPr.*$/su.exec(c[0])?.[0]];
    return [[...text.matchAll(/<a:t>([^<]*)/gu)].map((t) => t[1]).join(""), /<\/a:ln\w>|<a:tcPr[^>]*>/u.test(props) ? (/(?:srgbClr|schemeClr) val="(\w+)"/u.exec(props.replaceAll(/<a:ln\w.*?<\/a:ln\w>/gsu, ""))?.[1] ?? "") : "", /<a:rPr[^>]*>.*?val="(\w+)"/su.exec(text)?.[1] ?? ""].join(" ").trim();
  }));
const name = (d: DeckFolder, words: string, col: number): string => [...(d.lines(1).find((l) => l.includes(words)) ?? "").matchAll(/\{\w+\}/gu)][col]?.[0] ?? "";
/** The table with its last column coloured by its words. */
const STATES = await PLAIN.saved({ 1: ofTable((l) => `${l} · cell fills ${name(PLAIN, "Gig", 2)} C6EFCE, ${name(PLAIN, "Yawl", 2)} FFC7CE, ${name(PLAIN, "Skiff", 2)} C6EFCE · cell text ${name(PLAIN, "Gig", 2)} 006100, ${name(PLAIN, "Yawl", 2)} 9C0006, ${name(PLAIN, "Skiff", 2)} 006100`) });

test("a new row's cell, and one whose word changes, take the colours that their word has in the table", async () => {
  expect(looks(STATES).map((r) => r[2])).toEqual(["State", "Open C6EFCE 006100", "Shut FFC7CE 9C0006", "Open C6EFCE 006100"]);
  const s = await STATES.saved({ 1: (ls) => ls.flatMap((l) => (l.includes("Yawl") ? [l.replace("Shut", "Open"), "  | Punt | 7 | Shut |"] : l.includes("Skiff") ? [l.replace("Open", "Shut")] : [l])) });
  expect([looks(s).slice(2), s.not]).toEqual([[["Yawl", "9", "Open C6EFCE 006100"], ["Punt", "7", "Shut FFC7CE 9C0006"], ["Skiff", "2", "Shut FFC7CE 9C0006"]], []]);
  // A word that no cell has takes no colour of another's.
  const odd = await STATES.saved({ 1: at("Skiff", (l) => [l, "  | Punt | 7 | Let |"]) });
  expect(looks(odd).at(-1)).toEqual(["Punt", "7", "Let"]);
});

test("a row put after rows filled by turns takes the next of the two fills", async () => {
  const four = await deckFolder(deckOf([{ layout: "Title Only", pieces: [title("Berths"), table([["Boat", "Berth"], ["Gig", "4"], ["Yawl", "9"], ["Skiff", "2"], ["Punt", "7"]])] }]));
  const turns = await four.saved({ 1: ofTable((l) => `${l} · cell fills row 2 DDEBF7, row 3 F2F2F2, row 4 DDEBF7, row 5 F2F2F2`) });
  const s = await turns.saved({ 1: at("Punt", (l) => [l, "  | Raft | 8 |", "  | Cat | 1 |"]) });
  expect(looks(s).slice(1).map((r) => r.map((c) => c.split(" ")[1]).join(" "))).toEqual(["DDEBF7 DDEBF7", "F2F2F2 F2F2F2", "DDEBF7 DDEBF7", "F2F2F2 F2F2F2", "DDEBF7 DDEBF7", "F2F2F2 F2F2F2"]);
});

test("rows go to the order of their lines, each with its own colours, and the row put first has the header's look", async () => {
  const bold = await deckFolder(rewritten(STATES.file, SLIDE, (xml) => xml.replace(/<a:tr .*?<\/a:tr>/su, (r) => r.replaceAll(/<a:rPr ([^>]*?)(\/?)>/gu, '<a:rPr $1 b="1"$2>'))));
  const row = (d: DeckFolder, words: string): string => d.lines(1).find((l) => l.includes(words)) ?? "";
  const up = await STATES.saved({ 1: (ls) => ls.flatMap((l) => (l.includes("Skiff") ? [] : l.includes("Gig") ? [row(STATES, "Skiff"), l] : [l])) });
  expect([looks(up).map((r) => r.join("|")), up.not]).toEqual([["Boat|Berth|State", "Skiff|2|Open C6EFCE 006100", "Gig|4|Open C6EFCE 006100", "Yawl|9|Shut FFC7CE 9C0006"], []]);
  const first = await bold.saved({ 1: (ls) => ls.flatMap((l) => (l.includes("Gig") ? [] : l.includes("State") ? [row(bold, "Gig"), l] : [l])) });
  const weights = [...(partsOf(first.file).get(SLIDE) ?? "").matchAll(/<a:tr .*?<\/a:tr>/gsu)].map((r) => (r[0].match(/ b="1"/gu) ?? []).length > 0);
  expect([rowsOf(first).slice(0, 2).map((l) => l.replaceAll("**", "")), weights]).toEqual([["  | Gig | 4 | Open |", "  | Boat | Berth | State |"], [true, false, false, false]]);
  // New rows under a bold header are of the body.
  const more = await bold.saved({ 1: at("Skiff", (l) => [l, "  | Punt | 7 | Open |"]) });
  expect(rowsOf(more).at(-1)).toBe("  | Punt | 7 | Open |");
});

test("a column is put in, taken out and filled in one save with a row that goes, and one is not moved by its cells", async () => {
  const s = await PLAIN.saved({ 1: (ls) => cells((c, row) => [c[0] ?? "", ["Fee", "£3", "£4"][row] ?? "", c[2] ?? ""])(ls.filter((l) => !l.includes("Yawl"))) });
  expect([rowsOf(s), s.not]).toEqual([["  | Boat | Fee | State |", "  | Gig | £3 | Open |", "  | Skiff | £4 | Open |"], []]);
  const fewer = await PLAIN.saved({ 1: cells((c) => [c[0] ?? "", c[2] ?? ""]) });
  expect([rowsOf(fewer)[1], /w 9\.00/u.test(fewer.slide(1).find((l) => l.startsWith("table")) ?? "")]).toEqual(["  | Gig | Open |", true]);
  const swapped = await PLAIN.saved({ 1: cells((c) => [c[1] ?? "", c[0] ?? "", c[2] ?? ""]) });
  expect([swapped.same(PLAIN), swapped.not.length]).toEqual([true, 4]);
});

test("no row or column goes in, out or elsewhere through cells that are one", async () => {
  const merged = (xml: string, first: string, span: string, second: string, held: string): string => xml.replace(new RegExp(`<a:tc>((?:(?!<a:tc>).)*?>${first}<)`, "su"), `<a:tc ${span}="2">$1`).replace(new RegExp(`<a:tc>((?:(?!<a:tc>).)*?>)${second}<`, "su"), `<a:tc ${held}="1">$1<`);
  const [down, across] = [await deckFolder(rewritten(FILE, SLIDE, (x) => merged(x, "Gig", "rowSpan", "Yawl", "vMerge"))), await deckFolder(rewritten(FILE, SLIDE, (x) => merged(x, "Gig", "gridSpan", "4", "hMerge")))];
  const skiff = down.lines(1).find((l) => l.includes("Skiff")) ?? "";
  const row = await down.saved({ 1: (ls) => ls.flatMap((l) => (l === skiff ? [] : l.includes("Gig") ? [l, skiff] : [l])) });
  const column = await across.saved({ 1: cells((c) => [c[0] ?? "", "new", ...c.slice(1)]) });
  expect([row.same(down), row.not.length > 0, column.same(across), column.not.length > 0]).toEqual([true, true, true, true]);
});

test("a cell's paragraphs, breaks and marks are typed in it, and an empty one is filled in its column's look", async () => {
  const s = await PLAIN.saved({ 1: (ls) => ls.map((l) => l.replace("Yawl", "Yawl ¶ of oak↵old").replace(" 9 ", "  ").replace("Skiff", "**Skiff** 1 \\| 2")) });
  expect([rowsOf(s).slice(2), s.not]).toEqual([["  | Yawl ¶ of oak↵old |  | Shut |", "  | **Skiff** 1 \\| 2 | 2 | Open |"], []]);
  expect(partsOf(s.file).get(SLIDE)).toMatch(/Yawl<\/a:t><\/a:r>.*?<\/a:p><a:p>.*?of oak<\/a:t><\/a:r><a:br>.*?<a:t>old<.* b="1".*Skiff<.*> 1 \| 2</su);
  const blank = await STATES.saved({ 1: ofTable((l) => `${l} · text 14 pt`) });
  const emptied = await blank.saved({ 1: at("Skiff", (l) => l.replace(" 2 ", "  ")) });
  const filled = await emptied.saved({ 1: at("Skiff", (l) => l.replace(/\} {2}\|/u, "} 11 |")) });
  expect(/<a:tc>(?:(?!<a:tc>).)*>11</su.exec(partsOf(filled.file).get(SLIDE) ?? "")?.[0]).toMatch(/sz="1400"/u);
});

test("a row typed with no bars, at the left edge or as Markdown has it is a row, and two lines with a bar stay words", async () => {
  for (const typed of ["| Punt | 7 | Open |", "Punt | 7 | Open"]) expect(rowsOf(await PLAIN.saved({ 1: at("Skiff", (l) => [l, typed]) })).at(-1)).toBe("  | Punt | 7 | Open |");
  const words = await PLAIN.saved({ 1: at("Ask at", (l) => [l.replace(/: Ask.*$/u, ":"), "  Fee | Boat", "  £3 | Gig"]) });
  expect([words.slide(1).slice(-3, -1), words.noted.length]).toEqual([["  Fee | Boat", "  £3 | Gig"], 1]);
});

test("the table's line sets its size, its widths, its lines, its cells' colours and its header, and what it cannot be is not written", async () => {
  const line = (d: DeckFolder): string => d.slide(1).find((l) => l.startsWith("table")) ?? "";
  const set = (from: string | RegExp, to: string): Promise<Awaited<ReturnType<DeckFolder["saved"]>>> => PLAIN.saved({ 1: ofTable((l) => l.replace(from, to)) });
  const s = await set(/widths .*$/u, "widths 4.00, 2.00, 3.00 in · text 16 pt · lines 1 pt C00000 between rows · cell fills row 1 accent1 · cell text row 1 bg1 · no header row marked");
  for (const fact of ["widths 4.00, 2.00, 3.00 in", "text 16 pt", "lines 1 pt C00000 between rows", "row 1 1F4E79 (accent1)", "no header row marked"]) expect([fact, line(s).includes(fact)]).toEqual([fact, true]);
  expect([s.not, [...(partsOf(s.file).get(SLIDE) ?? "").matchAll(/<a:gridCol w="(\d+)"|<a:tblPr([^>]*)>/gu)].map((m) => m[1] ?? m[2]?.includes("firstRow"))]).toEqual([[], [false, "3657600", "1828800", "2743200"]]);
  const back = await s.saved({ 1: ofTable((l) => l.replace(/ · (?:lines 1 pt C00000 between rows|no header row marked)/gu, "")) });
  expect([line(back).includes("lines"), partsOf(back.file).get(SLIDE)?.includes('firstRow="1"')]).toEqual([false, true]);
  // As wide or as high as its line says, but no lower than its text.
  expect(line(await set(/w 9\.00(.*) · widths .*$/u, "w 6.00$1"))).toContain("widths 2.00, 2.00, 2.00 in");
  expect(line(await set("h 2.00", "h 3.00"))).toContain("h 3.00");
  for (const [from, to] of [["h 2.00", "h 0.80"], [/widths .*$/u, "widths 4.00, 5.00 in"], [/$/u, " · cell fills row 9 accent1"], [/$/u, " · cell fills row 2 greenish"]] as const) {
    const no = await set(from, to);
    expect([to, no.same(PLAIN), no.not.length]).toEqual([to, true, 1]);
  }
});

test("rows more than the table has room for move what stands under it down, its gap as it was, and a note with no room is told", async () => {
  const s = await PLAIN.saved({ 1: at("Skiff", (l) => [l, ...["Punt", "Cat", "Tug", "Raft"].map((n) => `  | ${n} | 7 | Shut |`)]) });
  const [t, note] = ["table", "text box"].map((k) => (/ y ([\d.]+) w [\d.]+ h ([\d.]+)/u.exec(s.slide(1).find((l) => l.startsWith(k)) ?? "") ?? []).slice(1).map(Number)) as [number[], number[]];
  expect((note[0] ?? 0) - (t[0] ?? 0) - (t[1] ?? 0)).toBeCloseTo(1.2, 1);
  const full = await PLAIN.saved({ 1: at("Skiff", (l) => [l, ...Array.from({ length: 12 }, (_, k) => `  | Punt ${k} | 7 | Shut |`)]) });
  expect(full.flags(1).length).toBeGreaterThan(0);
});

test("a row cut and put under another slide's table goes there with its own look, and a whole table is copied", async () => {
  const gig = STATES.lines(1).find((l) => l.includes("Gig")) ?? "";
  const s = await STATES.saved({ 1: at("Gig", () => []), 2: at("Cat", (l) => [l, gig]) });
  expect([looks(s, 1).map((r) => r[0]), looks(s, 2).at(-1), s.not]).toEqual([["Boat", "Yawl", "Skiff"], ["Gig", "4", "Open C6EFCE 006100"], []]);
  const lines = STATES.lines(1);
  const from = lines.findIndex((l) => l.includes("} table"));
  const copy = await STATES.saved({ 2: at("notes", (l) => [...lines.slice(from, from + 5).map((x) => x.replace("y 2.00", "y 4.00")), l]) });
  expect([looks(copy, 2).slice(2), copy.not]).toEqual([looks(STATES, 1), []]);
});

test("a table's rows typed again without their names are the rows that stood there, and one more among them is new", async () => {
  const d = await deckFolder(deckOf([{ layout: "Title Only", pieces: [title("Boats"), { kind: "table", name: "Boats", box: box(1, 2, 8, 1.6), rows: [["Boat", "State"], ["Gig", "ready"], ["Yawl", "late"], ["Skiff", "ready"]] }] }]));
  const rows = (of: DeckFolder): string[] => of.lines(1).filter((l) => l.startsWith("  | "));
  const s = await d.saved({ 1: (ls) => ls.flatMap((l) => (!l.startsWith("  | ") ? [l] : l.includes("Skiff") ? ["  | Cog | new |", "  | Skiff | ready |"] : [bare(l).replace("late", "ready")])) });
  expect([s.not, rows(s).toSpliced(3, 1), bare(rows(s)[3] ?? "")]).toEqual([[], rows(d).map((l) => l.replace("late", "ready")), "  | Cog | new |"]);
});
