// What a save tells of the lines it wrote: each change once, by the words and the look the file now has, and what
// follows from it that nobody typed.
import { expect, it } from "vitest";
import { field, HEADING, marked, para, run, tracked } from "../testing/word.ts";
import { cell, file, grid, itemOf, p, saved, under, written } from "../testing/word-folder.ts";

const text = file(p("Bridles"), p("Tie them above the middle."), p("One", itemOf(2)), p("Two", itemOf(2)), p("End."));
const changes = (told: string): string[] => told.split("\n").filter((l) => /^- (?!note)/u.test(l)).map((l) => l.slice(2));

it("a style's first line in a file tells its look once, and what a line the file had was before", async () => {
  const s = await saved(text, (all) => under("Tie them", "# Spars", "Ash bends.", "[Quote] So he said.")(written([/\} Bridles/u, "} # Bridles"])(all)));
  expect(s.told.match(/Heading 1 is new to this document/gu)).toHaveLength(1);
  expect(s.told).toMatch(/Heading 1 is new to this document: Calibri 16 pt bold black, .*\{\w+\} was Calibri 11 pt black;/u);
  expect(s.told).toMatch(/Quote is new to this document: (?!.* was ).*$/mu);
  const plain = await saved(file(p("Bridles", HEADING), p("Tie them."), p("End.")), written(["# Bridles", "Bridles"]));
  expect(plain.told).not.toContain("is new to this document");
});

it("a new line is told by its number, its style and the look it has in the file, with its words as typed", async () => {
  const s = await saved(text, under("Two", "- Three", "[List Bullet] - Dot", "Plain.", "[Arial 9 pt · 12 pt after] Looked."));
  expect(changes(s.told)).toEqual([
    'body.md line 5: new line "Three" (item 3. · Normal)',
    'body.md line 6: new line "Dot" (bullet · List Bullet)',
    'body.md line 7: new line "Plain." (Normal)',
    'body.md line 8: new line "Looked." (Normal · Arial 9 pt · 12 pt after)',
  ]);
});

it("a line cut and put in elsewhere is told as moved, once, with the line it came from, and one that others left behind is not", async () => {
  const s = await saved(text, ([a = "", b = "", c = "", d = "", e = "", end = ""]) => [a, c, d, e, b, end]);
  expect([changes(s.told), s.notes]).toEqual([['body.md line 5: moved "Tie them above the middle." here from line 2'], ["moved_as_delete_insert"]]);
});

it("a line cut in two tells the words that went and the line they make", async () => {
  const s = await saved(text, (all) => all.flatMap((l) => (l.includes("Tie") ? [l.replace(" above the middle.", "."), "Above the middle."] : [l])));
  expect(changes(s.told)).toEqual(['body.md line 2: "them above the middle" → "them"', 'body.md line 3: new line "Above the middle." (Normal)']);
});

it("the empty paragraph that ends the text is told as kept, and so is the last section's line, whose page set-up is still read", async () => {
  const gone = await saved(text, (all) => [(all.at(-1) ?? "").replace("margins 72 pt", "margins 36 pt")]);
  expect([gone.lines, gone.notes]).toEqual([[""], ["paragraph_emptied"]]);
  expect(gone.told).toContain("page setup of its section: margins 36 pt");
  expect((await saved(text, (all) => written(["End.", "Ended."])(all.slice(0, -1)))).notes).toEqual(["end_kept"]);
});

it("a field that points at what the save took out is named with what Word prints there", async () => {
  const from = file(para(`${run("See ")}${field("REF _Ref1 \\h", "Water")}${run(".")}`), p("Then:"), para(marked("_Ref1", 4, run("Water"))), p("End."));
  const s = await saved(from, (all) => all.filter((l) => !/\} (?:\[.*\] )?Water/u.test(l)));
  expect(s.notes).toEqual(["left_pointing"]);
  expect(s.told).toMatch(/Left pointing at nothing by this save:\n- body\.md line 1: /u);
});

it("a link typed in a note puts the bookmark it needs on the heading it names, and says so", async () => {
  const s = await saved(file(p("Bridles", HEADING), p("Tie them."), p("End.")), { "body.md": written(["them.", "them.[^1]"]), "notes.md": "[^1]: See [the bridles](#Bridles).\n" });
  const name = /<w:bookmarkStart [^>]*w:name="([^"]+)"\/>.*Bridles/su.exec(s.xml())?.[1];
  expect(name).toBeDefined();
  expect(s.xml("/word/footnotes.xml")).toContain(`w:anchor="${name}"`);
});

it("a word struck and written with changes tracked is one change, whole, though the file holds it in two runs", async () => {
  const from = file(para(`${run("The qu")}${run("ay is mended.")}`), p("End."));
  const s = await saved(from, written(["quay", "crane"]), { tracked: true });
  expect(changes(s.told)).toEqual(['body.md line 1: "quay" → "crane"']);
  expect(s.xml().replace(/<w:del .*?<\/w:del>/gsu, "").replace(/<[^>]*>/gu, "")).toContain("The crane is mended.");
});

it("words struck in another person's pending words stay theirs, with the deletion inside, and both are pending", async () => {
  const from = file(para(`${run("Log: ")}${tracked("ins", 5, "all is very well")}`), p("End."));
  const s = await saved(from, written([" very", ""]), { tracked: true });
  expect(s.xml()).toMatch(/<w:ins [^>]*w:author="(?!Ann)[^"]*"[^>]*>(?:(?!<\/w:ins>).)*<w:del [^>]*w:author="Ann Teal"/su);
  expect(s.lines.filter((l) => l.includes("↳"))).toHaveLength(2);
});

it("a table's row and a cell filled are each told once, by the words typed", async () => {
  const s = await saved(file(p("Words."), grid("", cell("Oak") + cell(""), cell("Ash") + cell("2")), p("End.")), (all) => under("Ash", "| Elm | 3 |")(written(["|  |", "| 1 |"])(all)));
  expect(changes(s.told).filter((l) => l.includes("Elm"))).toHaveLength(1);
  expect(changes(s.told)).toHaveLength(2);
});
