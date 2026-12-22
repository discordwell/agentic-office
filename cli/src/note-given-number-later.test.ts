// A line's note deleted and another given its number later in that line, "at noon[^2] today" to "at noon today[^2]" with
// a new [^2] line in notes.md: the old note goes and the new one stands at its word. The save moved the old note to the
// new word, refused the new note's line as moved, and left the file so. A note's line typed again anywhere in notes.md,
// its mark still in its place, is that note with its words changed, also under another number.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { para, SAVES } from "./testing/lists.ts";
import { noteRef, partText, wordMadeFile } from "./testing/word-notes.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const run = (words: string): string => `<w:r><w:t xml:space="preserve">${words}</w:t></w:r>`;
const NOTES = ["Ferry log.", "Tide table.", "Letter of May."] as const;

/** Three notes, the first two in one line. */
const quay = (notes: readonly string[] = NOTES): string =>
  wordMadeFile(
    "Quay history.docx",
    [
      `<w:p>${run("The quay was built")}${noteRef("footnote", 1)}${run(" and flooded at noon")}${noteRef("footnote", 2)}${run(" that same day.")}</w:p>`,
      `<w:p>${run("A letter survives")}${noteRef("footnote", 3)}${run(" in the chapel.")}</w:p>`,
      para("Nothing else is known."),
    ].join(""),
    { footnotes: notes },
  );

const notesFile = (file: string): string => join(`${file}.ao`, "notes.md");
const editNotes = (file: string, edit: (lines: string[]) => string[]): void =>
  writeFileSync(notesFile(file), edit(readFileSync(notesFile(file), "utf8").split("\n")).join("\n"));
/** The lines without `words`' one, and `line` typed after the last. */
const typedAnew = (words: string, line: string) => (lines: string[]) => [
  ...lines.filter((l) => l !== "" && !l.includes(words)),
  line,
  "",
];

/** The words of a paragraph's or note's markup, struck ones left out, or with `was` as it was before the changes. */
const wordsOf = (xml: string, was: boolean): string =>
  [
    ...xml
      .replace(was ? /<w:ins [\s\S]*?<\/w:ins>/gu : /<w:del [\s\S]*?<\/w:del>/gu, "")
      .matchAll(/<w:(?:t|delText)(?: [^>]*)?>([^<]*)<|<w:footnoteReference [^>]*w:id="(\d+)"/gu),
  ]
    .map((m) => (m[2] === undefined ? m[1] : `<${m[2]}>`))
    .join("");

/** The body with each note's words where its reference stands, as the changes leave it, or as it `was`. */
function read(file: string, was = false): string {
  const notes = new Map(
    [...partText(file, "/word/footnotes.xml").matchAll(/<w:footnote [^>]*w:id="(\d+)"[\s\S]*?<\/w:footnote>/gu)].map(
      (m) => [m[1], wordsOf(m[0], was).trim()] as const,
    ),
  );
  return wordsOf(mainXml(file), was).replace(/<(\d+)>/gu, (_, id: string) => `<${notes.get(id) ?? "none"}>`);
}

const WAS =
  "The quay was built<Ferry log.> and flooded at noon<Tide table.> that same day.A letter survives<Letter of May.> in the chapel.Nothing else is known.";

describe.each(SAVES)("saved $how", ({ flags }) => {
  const saved = async (body: (l: string) => string, notes: (ls: string[]) => string[]) => {
    const file = quay();
    expect((await runAo(["open", file], {})).exit).toBe(0);
    expect(read(file)).toBe(WAS);
    editBody(file, (ls) => ls.map(body));
    editNotes(file, notes);
    const out = await runAo(["save", file, ...flags], {});
    expect(out.exit, out.text).toBe(0);
    if (flags.length > 0) expect(read(file, true)).toBe(WAS);
    return file;
  };

  it("a new note given a deleted one's number later in the line stands at its word", async () => {
    const file = await saved(
      (l) => l.replace("at noon[^2] that same day", "at noon that same day[^2]"),
      typedAnew("Tide table", "[^2]: Parish book."),
    );
    expect(read(file)).toBe(
      WAS.replace("noon<Tide table.> that same day", "noon that same day<Parish book.>"),
    );
  });

  it("and earlier in the line", async () => {
    const file = await saved(
      (l) => l.replace("flooded at noon[^2]", "flooded[^2] at noon"),
      typedAnew("Tide table", "[^2]: Parish book."),
    );
    expect(read(file)).toBe(WAS.replace("flooded at noon<Tide table.>", "flooded<Parish book.> at noon"));
  });

  it("and beside other words the line changes", async () => {
    const file = await saved(
      (l) => l.replace("at noon[^2] that same day", "at dawn that same week[^2]"),
      typedAnew("Tide table", "[^2]: Parish book."),
    );
    expect(read(file)).toBe(
      WAS.replace("noon<Tide table.> that same day", "dawn that same week<Parish book.>"),
    );
  });

  it("and with its line in the old one's place, past another note of the line", async () => {
    const file = await saved(
      (l) => l.replace("built[^1] and flooded at noon[^2] that same", "built and flooded at noon[^2] that[^1] same"),
      (ls) => ls.map((l) => (l.includes("Ferry log") ? "[^1]: Parish book." : l)),
    );
    expect(read(file)).toBe(WAS.replace("<Ferry log.>", "").replace(" that same", " that<Parish book.> same"));
  });

  it("and before the words the old note was on, at the line's end", async () => {
    const file = await saved(
      (l) => l.replace("survives[^3] in the chapel.", "survives in the chapel.[^3]"),
      (ls) => ls.map((l) => (l.includes("Letter of May") ? "[^3]: Parish book." : l)),
    );
    expect(read(file)).toBe(
      WAS.replace("<Letter of May.>", "").replace("chapel.", "chapel.<Parish book.>"),
    );
  });

  it("a note's line typed again at the end, its mark in its place, is that note with these words", async () => {
    const file = await saved(
      (l) => l.replace("in the chapel", "in the mill"),
      typedAnew("Ferry log", "[^1]: Ferry book."),
    );
    expect(read(file)).toBe(WAS.replace("Ferry log", "Ferry book").replace("chapel", "mill"));
  });

  it("the notes typed again under other numbers, a word of one changed, keep that note's look", async () => {
    const green = '<w:r><w:rPr><w:color w:val="00B050"/><w:spacing w:val="20"/></w:rPr><w:t>';
    const file = quay(["Ferry log.", `Tide table of the </w:t></w:r>${green}spring moon.`, "Letter of May."]);
    await runAo(["open", file], {});
    editBody(file, (ls) =>
      ls.map((l) =>
        l
          .replace("[^2]", "[^3]")
          .replace("[^1]", "[^2]")
          .replace("The quay", "The quay[^1]")
          .replace("survives[^3]", "survives[^4]"),
      ),
    );
    editNotes(file, (ls) => [
      "[^1]: Parish book.",
      ...ls.map((l) =>
        l
          .replace(/^\{[0-9a-z]{6}\} /u, "")
          .replace(/\[\^(\d)\]/u, (_, n: string) => `[^${Number(n) + 1}]`)
          .replace("spring", "winter"),
      ),
    ]);
    const out = await runAo(["save", file, ...flags], {});
    expect(out.exit, out.text).toBe(0);
    expect(read(file)).toBe(
      WAS.replace("The quay", "The quay<Parish book.>").replace("Tide table.", "Tide table of the winter moon."),
    );
    expect(partText(file, "/word/footnotes.xml")).toMatch(
      /<w:color w:val="00B050"\/><w:spacing w:val="20"\/><\/w:rPr><w:t[^>]*>[^<]*moon\./u,
    );
    expect(mainXml(file)).not.toContain("<w:del ");
  });
});

// A note in a form's kept block, whose words the body shows as an object: no line has its mark, and its line of notes.md
// typed again without its {anchor} was refused, "[^1] is in no line of the body".
describe.each(SAVES)("a note no line of the body shows, its line typed again, $how", ({ flags }) => {
  const WAS_KEPT = "The harbour rules<Set in March.> hold.Boats queue at the lock<Two at a time.> by day.";
  const opened = async (): Promise<string> => {
    const file = wordMadeFile(
      "Lock rules.docx",
      [
        `<w:sdt><w:sdtPr><w:alias w:val="Rules"/><w:id w:val="4711"/></w:sdtPr><w:sdtContent><w:p>${run("The harbour rules")}${noteRef("footnote", 1)}${run(" hold.")}</w:p></w:sdtContent></w:sdt>`,
        `<w:p>${run("Boats queue at the lock")}${noteRef("footnote", 2)}${run(" by day.")}</w:p>`,
      ].join(""),
      { footnotes: ["Set in March.", "Two at a time."] },
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    expect(read(file)).toBe(WAS_KEPT);
    return file;
  };
  const bare = (ls: string[]): string[] => ls.map((l) => l.replace(/^\{[0-9a-z]{6}\} /u, ""));

  it("with a word of it changed", async () => {
    const file = await opened();
    editNotes(file, (ls) => bare(ls).map((l) => l.replace("March", "April")));
    const out = await runAo(["save", file, ...flags], {});
    expect(out.exit, out.text).toBe(0);
    expect(read(file)).toBe(WAS_KEPT.replace("March", "April"));
  });

  it("beside a new note", async () => {
    const file = await opened();
    editBody(file, (ls) => ls.map((l) => l.replace("by day.", "by day[^3].")));
    editNotes(file, (ls) => [
      ...bare(ls).flatMap((l) => (l === "" ? [] : [l.replace("March", "April")])),
      "[^3]: From six.",
      "",
    ]);
    const out = await runAo(["save", file, ...flags], {});
    expect(out.exit, out.text).toBe(0);
    expect(read(file)).toBe(WAS_KEPT.replace("March", "April").replace("by day.", "by day<From six.>."));
  });

  it("and one given its number in a line is a new note", async () => {
    const file = await opened();
    editBody(file, (ls) => ls.map((l) => l.replace("by day.", "by day[^1].")));
    editNotes(file, (ls) => bare(ls).map((l) => l.replace("Set in March.", "From six.")));
    await runAo(["save", file, ...flags], {});
    expect(read(file)).toContain("The harbour rules<Set in March.>");
  });
});
