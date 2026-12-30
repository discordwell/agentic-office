// The names that lines of the folder have, {q1aaaa}: one that no line of the document has is no name, and its line is
// new; one a sign off that of a line that stands nowhere now is that line; and one in two files is refused. A
// line keeps its name for as long as it stands, on every machine.
import { afterEach, expect, test } from "vitest";
import { each } from "../../calls/src/testing/each.ts";
import { para, partOf, run } from "../../calls/src/testing/word.ts";
import { cell, file, grid, p, under } from "../../calls/src/testing/word-folder.ts";
import { anchoredLines, backOnThisMachine, changedOutside, onAnotherMachine } from "./testing/anchors.ts";
import { bodyFiles, copied, removeCopies } from "./testing/files.ts";
import { ao } from "./testing/kinds.ts";
import { openedOn, savedOn, textIn, type Edit, type OnDisk } from "./testing/word-saved.ts";

afterEach(() => {
  removeCopies();
  backOnThisMachine();
});

const STORE = "The store is open until six.";
/** A store's rules, whose second line has a look that no style gives it, by which it is known again. */
const store = (...more: string[]): Uint8Array =>
  file(p("The store holds what a boat needs."), para(`<w:r><w:rPr><w:smallCaps/></w:rPr><w:t>${STORE}</w:t></w:r>`, { props: '<w:ind w:left="431"/>' }), ...more, grid("", cell("Item") + cell("Count"), cell("Bailer") + cell("1")), p("Ask at the desk."));
const saved = async (bytes: Uint8Array, typed: Edit, ...flags: string[]): Promise<OnDisk> => savedOn(await openedOn(bytes), typed, ...flags);
const nameOf = (lines: readonly string[], part: string): string => /^\{(\w{6})\}/u.exec(lines.find((l) => l.includes(part)) ?? "")?.[1] ?? "";
const off = (name: string): string => `${name.slice(0, 5)}${name.endsWith("x") ? "y" : "x"}`;
/** The words of each paragraph of the file. */
const texts = (bytes: Uint8Array): string[] =>
  [...partOf(bytes).matchAll(/<w:p[ >].*?<\/w:p>/gsu)].map(([p]) => [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((m) => m[1]).join("")).filter((t) => t !== "");
const told = (text: string): string[] => text.split("\n").filter((l) => /\bno anchors? of this document\b/u.test(l));

test("lines with names of the writer's own are new lines, items, rows and tables, told once for all, tracked or not", async () => {
  const more = ["{q1} # House rules", "{q2aaaa} Keep the slip clear.", '↳ comment on "slip": Which one?', "{q3aaaa} - Ropes are coiled.", "- {q4aaaa} Oars are racked.", "{q2aaaa} Nobody dives.", "{q5aaaa} ⟦table⟧", "{q6aaaa} | What | Price |", "| {q7aaaa} Berth | {q8aaaa} 40 |"];
  for (const flags of [[], ["--track"]]) {
    const s = await saved(store(), (l) => under("Bailer", "{qx7qx7} | Spare fender | 2 |")(under(STORE, ...more)(l)), ...flags);
    const added = ["House rules", "Keep the slip clear.", "Ropes are coiled.", "Oars are racked.", "Nobody dives.", "What", "Price", "Berth", "40"];
    expect(texts(s.bytes)).toEqual(["The store holds what a boat needs.", STORE, ...added, "Item", "Count", "Bailer", "1", "Spare fender", "2", "Ask at the desk."]);
    expect(s.lines.find((l) => l.includes("↳ comment"))).toContain('on "slip": Which one?');
    expect(told(s.said)).toEqual([expect.stringMatching(/\{q1\} and \d+ more are no anchors of this document/u)]);
    expect(s.text("body.md")).not.toContain("{q");
  }
});

test("a name one sign off that of a line that stands nowhere now is that line, with its look; of one that stands it is a new line", async () => {
  let [was, typed] = ["", ""];
  const s = await saved(store(), (all) => {
    was = nameOf(all, STORE);
    typed = off(was);
    return all.map((l) => l.replace(`{${was}}`, `{${typed}}`).replace("until six", "until nine"));
  });
  expect(told(s.said)).toEqual([expect.stringContaining(`{${typed}} is no anchor of this document: read as {${was}}, which is on no other line`)]);
  expect(partOf(s.bytes)).toMatch(/<w:ind w:left="431"\/>(?:(?!<\/w:p>)[\s\S])*<w:smallCaps\/>(?:(?!<\/w:p>)[\s\S])*nine/u);
  const same = await saved(store(), (all) => all.map((l) => l.replace(`{${nameOf(all, STORE)}}`, `{${off(nameOf(all, STORE))}}`)));
  expect(same.bytes).toEqual(store());
  const beside = await saved(store(), (all) => under(STORE, `{${off(nameOf(all, STORE))}} Oil is kept outside.`)(all));
  expect(texts(beside.bytes).slice(0, 3)).toEqual(["The store holds what a boat needs.", STORE, "Oil is kept outside."]);
  // The whole text typed anew with names of the writer's own is the text it was, but for the word that changed.
  const all = await saved(store(), (l) => l.map((x, k) => x.replace(/^\{\w{6}\}/u, `{r${k}aaaa}`).replace("until six", "until nine")));
  expect(all.said).toContain("1 change,");
  expect(texts(all.bytes)).toEqual(texts(store()).map((t) => t.replace("until six", "until nine")));
});

test("words that a template has in braces are never left out unsaid: their line is given back with the two ways to write it, which are written", async () => {
  await each([["{tenant} pays the rent."], ["{party1} Both sign."], ["{date1}, the day it starts"]], async (line) => {
    const s = await saved(store(), under(STORE, line));
    const word = line.slice(0, line.indexOf("}") + 1);
    expect([s.exit, s.bytes, told(s.said)]).toEqual([1, store(), []]);
    expect(s.said).toContain(`write its words alone, or \\${word} where they start with words in braces.`);
    expect(texts((await savedOn(s.path, (l) => l.map((x) => (x.startsWith(word) ? `\\${x}` : x)))).bytes)[2]).toBe(line);
  });
});

test("a name on lines of two files is refused with both, and neither line is written", async () => {
  const entry = (n: number): string => p(`Entry ${n} of the ferry log gives the hour, the tide and the number of boats at the slip, and who was on watch.`);
  const part = (title: string, from: number): string => para(`<w:r><w:t>${title}</w:t></w:r>`, { props: '<w:pStyle w:val="Heading1"/>' }) + Array.from({ length: 80 }, (_, k) => entry(from + k)).join("");
  const log = file(part("Spring", 100), part("Autumn", 200));
  const path = await openedOn(log);
  expect(bodyFiles(path)).toEqual(["body/01-spring.md", "body/02-autumn.md"]);
  const line = textIn(path, "body/01-spring.md").split("\n").find((l) => l.includes("Entry 105")) ?? "";
  const s = await savedOn(path, { "body/02-autumn.md": under("Entry 210", line) });
  expect([s.exit, s.bytes]).toEqual([1, log]);
  for (const named of bodyFiles(path)) expect(s.said).toContain(named);
});

test("the lines of a file whose paragraphs have ids of their own or none keep their names at every open, on every machine, through a save, an undo and another program's change", () => each([["ids of their own", true], ["none", false]] as const, async (_, own) => {
  let id = 0x2b41c07a;
  const text = (words: string): string => para(words === "" ? "" : run(words), own ? { id: (id += 0x01f3a5).toString(16).toUpperCase() } : {});
  const cells = (...words: string[]): string => `<w:tr>${words.map((w) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${text(w)}</w:tc>`).join("")}</w:tr>`;
  const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${cells("Hemp", "12")}${cells("Sisal", "12")}${cells("", "12")}</w:tbl>`;
  // Lines that differ, lines alike, lines with no words, and rows alike.
  const loft = file(...["The loft opens at seven.", "", "Signed:", "Each bay holds four racks.", "", "Signed:"].map(text), table, text("The loft closes at dusk."));
  const named = (path: string): string[] => anchoredLines(path).map((l) => `${l.anchor} ${l.rest}`);
  const both = (a: readonly string[], b: readonly string[]): number => a.filter((l) => b.includes(l)).length;
  onAnotherMachine();
  const path = await openedOn(loft, "Loft.docx");
  const first = named(path);
  expect(new Set(anchoredLines(path).map((l) => l.anchor)).size).toBe(first.length);
  onAnotherMachine();
  expect(named(await openedOn(loft, "Loft.docx"))).toEqual(first);
  const s = await savedOn(path, (l) => under("The loft opens", "Boots stay at the door.")(l.map((x) => x.replace("four racks", "five racks"))));
  const after = named(path);
  expect([s.exit, both(first, after)]).toEqual([0, first.length - 1]);
  await ao("close", path);
  await ao("open", path);
  expect(named(path)).toEqual(after);
  changedOutside(path, (xml) => xml.replace("at dusk", "at nine").replace("<w:body>", `<w:body>${para(run("Hours"))}`));
  await ao("open", path);
  expect([named(path).length, both(after, named(path))]).toEqual([after.length + 1, after.length - 1]);
  const undone = await openedOn(loft, "Loft.docx");
  await savedOn(undone, (l) => l.map((x) => x.replace("at dusk", "at six")), "--close");
  const six = copied(undone, "Loft.docx");
  await ao("undo", undone);
  await ao("open", undone);
  expect(named(undone)).toEqual(first);
  onAnotherMachine();
  await ao("open", six);
  expect(both(first, named(six))).toBe(first.length - 1);
}));
