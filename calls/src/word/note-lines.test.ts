// Footnotes and endnotes in the folder: a mark in the text and its line in notes.md. Which note stands where is read
// from the saved file, each mark as its note's words.
import { expect, it, test } from "vitest";
import { each } from "../testing/each.ts";
import { changed, named } from "../testing/calls.ts";
import { turned } from "../testing/word-marks.ts";
import { bare, file, laidOut, p, saved, type SaveAs, type WordSaved } from "../testing/word-folder.ts";
import { link, noteMark, para, partOf, run, table, word } from "../testing/word.ts";

type Lines = (lines: string[]) => readonly string[];
type Typed = { readonly body?: Lines; readonly notes?: Lines | string };
const swap = (...pairs: readonly (readonly [string, string])[]): Lines => (all) =>
  all.map((l) => l.replace(/\[\^e?\d+\](?!:)|[^[]+|\[/gu, (m) => pairs.reduce((t, [was, now]) => (t === m ? t.replace(was, now) : t), m)));
const without = (text: string): Lines => (all) => all.filter((l) => !l.includes(text));
const plus = (...more: string[]): Lines => (all) => [...all, ...more];
const save = (made: Uint8Array, { body = (l) => l, notes = (l) => l }: Typed, as: SaveAs = {}): Promise<WordSaved> => saved(made, { "body.md": body, "notes.md": notes }, as);
const done = async (made: Uint8Array, typed: Typed, as: SaveAs = {}): Promise<Uint8Array> => {
  const s = await save(made, typed, as);
  expect(s.problems).toEqual([]);
  return s.file;
};
/** The text's lines, each mark as its note's words in < >. */
async function read(made: Uint8Array): Promise<string[]> {
  const files = await laidOut(made);
  const lines = (path: string): string[] => (files.get(path) ?? "").split("\n").map(bare).filter((l) => l !== "" && !/^\s*↳|⟦(?:end|table)|^\[Calibri 1 pt/u.test(l));
  const says = new Map(lines("notes.md").map((l) => [/^\[\^e?\d+\]/u.exec(l)?.[0] ?? "", l.replace(/^\[\^e?\d+\]: /u, "")]));
  return lines("body.md").map((l) => l.replace(/\[\^e?\d+\]/gu, (m) => `<${says.get(m) ?? "no note"}>`));
}
const LOCK = word(
  para(run("The gate hangs.") + noteMark(1)) + para(run("The toll is a penny.") + noteMark(2) + run(" High water is at noon.") + noteMark(3)) + table([["Oats", "1"]]) + p("End."),
  { footnotes: { 1: "Ledger.", 2: "Toll book.", 3: "Tide table." } },
);
const WHOLE = ["The gate hangs.<Ledger.>", "The toll is a penny.<Toll book.> High water is at noon.<Tide table.>", "| Oats | 1 |", "End."];

test("the first footnote or endnote of a file has its part, its styles and its settings as Word makes them", () =>
  each([["footnote"], ["endnote"]] as const, async (name) => {
    const made = file(p("The gate hangs."), p("End."));
    const gate = await named(made, "hangs");
    const now = (await changed(made, [name === "footnote" ? { footnote: gate, text: "Ledger." } : { endnote: gate, text: "Ledger." }])).file;
    expect(await read(now)).toEqual(["The gate hangs.<Ledger.>", "End."]);
    const cap = `${name[0]?.toUpperCase()}${name.slice(1)}`;
    expect(partOf(now)).toMatch(new RegExp(`<w:rStyle w:val="${cap}Reference"/></w:rPr><w:${name}Reference w:id="1"/>`, "u"));
    const part = partOf(now, `/word/${name}s.xml`);
    for (const x of [`<w:${name} w:type="separator" w:id="-1">`, `<w:pStyle w:val="${cap}Text"/>`, `<w:${name}Ref/>`]) expect(part).toContain(x);
    for (const x of [`w:styleId="${cap}Text"`, `w:styleId="${cap}Reference"`]) expect(partOf(now, "/word/styles.xml")).toContain(x);
    expect(partOf(now, "/word/settings.xml")).toContain(`<w:${name}Pr><w:${name} w:id="-1"/><w:${name} w:id="0"/></w:${name}Pr>`);
  }));

test("notes keep their words and take their numbers from the order of their marks, tracked or not", async () => {
  const cases: readonly (readonly [string, Typed, readonly string[]])[] = [
    ["a new one under any free number stands at its mark, and those after it count on", { body: swap(["hangs.", "hangs well.[^9]"]), notes: plus("[^9]: The smith.") }, ["The gate hangs well.<The smith.><Ledger.>", ...WHOLE.slice(1)]],
    ["a new one under the number that another keeps", { body: swap(["End.", "End.[^1]"]), notes: plus("[^1]: The smith.") }, [...WHOLE.slice(0, -1), "End.<The smith.>"]],
    ["one goes with its line in notes.md, and its mark with it", { notes: without("Toll book") }, [WHOLE[0] ?? "", "The toll is a penny. High water is at noon.<Tide table.>", ...WHOLE.slice(2)]],
    ["one goes with its line of the text", { body: without("The gate") }, WHOLE.slice(1)],
    ["other words, with the marks counted on by hand after one was taken out", { body: (all) => swap(["[^2]", "[^1]"], ["[^3]", "[^2]"])(without("The gate")([...all]) as string[]), notes: (all) => without("Ledger")(all).map((l) => l.replace("[^2]", "[^1]").replace("[^3]", "[^2]").replace("Tide table", "Tide tables")) }, ["The toll is a penny.<Toll book.> High water is at noon.<Tide tables.>", ...WHOLE.slice(2)]],
    ["a new one given the number of one that is taken out", { body: (all) => swap(["End.", "End.[^1]"])(swap(["[^1]", ""])([...all]) as string[]), notes: (all) => all.map((l) => (l.includes("Ledger") ? "[^1]: The smith." : l)) }, ["The gate hangs.", ...WHOLE.slice(1, 3), "End.<The smith.>"]],
    ["in the cells of a row, a new row and a new table", { body: (all) => all.flatMap((l) => (l.includes("| Oats") ? [l.replace("Oats", "Oats[^7]"), "| Rye | 2[^8] |"] : l.includes("End.") ? [l, "", "| Lot | Mark[^9] |", "| 4 | B |"] : [l])), notes: plus("[^7]: Dry.", "[^8]: Damp.", "[^9]: Chalk.") }, [...WHOLE.slice(0, 2), "| Oats<Dry.> | 1 |", "| Rye | 2<Damp.> |", "End.", "| Lot | Mark<Chalk.> |", "| 4 | B |"]],
  ];
  for (const tracked of [false, true])
    await each(cases, async (_, typed, now) => {
      const s = await done(LOCK, typed, { tracked });
      const settled = tracked ? (await saved(s, { "body.md": turned("accept"), "notes.md": turned("accept") })).file : s;
      expect(await read(settled)).toEqual(now);
      if (tracked) expect(await read((await saved(s, { "body.md": turned("reject"), "notes.md": turned("reject") })).file)).toEqual(WHOLE);
      // Word reads the notes in the order of their ids, which a changed file has in the order of the marks.
      const ids = [...partOf(settled).matchAll(/<w:footnoteReference w:id="(\d+)"/gu)].map((m) => Number(m[1]));
      expect(ids).toEqual([...ids].sort((a, b) => a - b));
    });
});

test("notes.md typed again with no names is the same notes, an edit of one with it", async () => {
  const again: Lines = (all) => all.map((l) => bare(l).replace("Toll book", "Toll books"));
  expect(await read(await done(LOCK, { notes: again }))).toEqual(WHOLE.map((l) => l.replace("Toll book", "Toll books")));
});

test("a mark whose note nobody can tell is refused with what to write, and no note goes", async () => {
  const s = await save(LOCK, { body: swap(["End.", "End.[^8]"]) });
  expect([s.problems.map((x) => /A new note is \[\^8\] right after its words/u.test(x.said)), await read(s.file)]).toEqual([[true], WHOLE]);
});

test("a save that takes, adds and moves no note leaves its part and the ids of its marks as they are", async () => {
  const odd = word(para(run("The gate hangs.") + noteMark(5)) + para(run("The toll.") + noteMark(2)), { footnotes: { 2: "Toll book.", 5: "Ledger." } });
  const now = await done(odd, { body: swap(["The toll.", "The old toll."]) });
  expect([partOf(now, "/word/footnotes.xml"), partOf(now).match(/w:id="\d"/gu)]).toEqual([partOf(odd, "/word/footnotes.xml"), ['w:id="5"', 'w:id="2"']]);
});

test("a note goes out of a link's words and into them, and the link stays whole", async () => {
  const made = word(para(run("See ") + link("rId20", run("the rules") + noteMark(1) + run(" of May")) + run(".")) + para(run("End.") + noteMark(2)), { links: { rId20: "https://alder.example/rules" }, footnotes: { 1: "Ledger.", 2: "Toll book." } });
  const gone = await done(made, { notes: without("Ledger") });
  expect(await read(gone)).toEqual(["See [the rules of May](https://alder.example/rules).", "End.<Toll book.>"]);
  const s = await done(gone, { body: swap(["the rules of May", "the rules[^9] of May"]), notes: plus("[^9]: Tide table.") });
  expect((await read(s))[0]).toBe("See [the rules<Tide table.> of May](https://alder.example/rules).");
  expect(partOf(s).match(/<w:hyperlink/gu)).toHaveLength(1);
});
