// A note is written the way the folder shows one: its [^N] right after its words in a body line, and a line
// "[^N]: its words" in notes.md. A save adds it, directly or as Word records an inserted note, in a file with notes and
// in one with none, whose notes part, note styles and settings it makes as Word does. A note's words edit, and a note's
// lines deleted in notes.md delete it, as a body line's do; a file with notes and lists keeps them through a save.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { level, noteRef, partText, wordMadeFile } from "./testing/word-notes.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const p = (...runs: string[]): string =>
  `<w:p>${runs.map((r) => (r.startsWith("<") ? r : `<w:r><w:t xml:space="preserve">${r}</w:t></w:r>`)).join("")}</w:p>`;
const notesFile = (file: string): string => join(`${file}.ao`, "notes.md");
const notesLines = (file: string): string[] =>
  existsSync(notesFile(file)) ? readFileSync(notesFile(file), "utf8").split("\n") : [];
const writeNotes = (file: string, edit: (lines: string[]) => string[]): void =>
  writeFileSync(notesFile(file), edit(notesLines(file)).join("\n"));
const replaced =
  (from: string, to: string) =>
  (lines: string[]): string[] =>
    lines.map((l) => l.replace(from, to));
const added =
  (...more: string[]) =>
  (lines: string[]): string[] => [...lines.filter((l) => l !== ""), ...more, ""];
const opened = (file: string, tracked: boolean) =>
  runAo(["open", file, ...(tracked ? ["--track"] : [])], {});

/** A part's paragraphs: each one's words, its note references in order ("f1", "e2"), and its tracked marks. */
function paras(xml: string): { words: string; refs: string[]; ins: boolean; del: boolean }[] {
  return [...xml.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].map((m) => ({
    words: [...m[0].matchAll(/<w:(?:t|delText)(?: [^>]*)?>([^<]*)</gu)].map((t) => t[1]).join(""),
    refs: [...m[0].matchAll(/<w:(footnote|endnote)Reference w:id="(\d+)"\/>/gu)].map(
      (r) => `${r[1]?.[0] ?? ""}${r[2] ?? ""}`,
    ),
    ins: m[0].includes("<w:ins "),
    del: m[0].includes("<w:del "),
  }));
}
const paraWith = (xml: string, words: string) => paras(xml).find((x) => x.words.includes(words));

const RULES = [
  p("Wexcombe Hall hire rules"),
  p("The hall is hired by the day."),
  p("Chairs are stacked after use."),
].join("");
const twoNotes = (): string =>
  wordMadeFile(
    "Wexcombe Hall rules with notes.docx",
    [
      p("The hall is hired by the day.", noteRef("footnote", 1)),
      p("Chairs are stacked after use."),
      p("Keys go back to the caretaker.", noteRef("footnote", 2)),
    ].join(""),
    { footnotes: ["Bookings close a week ahead.", "Ask the caretaker for a spare."] },
  );

describe("a new note", () => {
  for (const tracked of [false, true])
    it(`is added to a file with none, with its part, styles and settings as Word makes them${tracked ? ", tracked" : ""}`, async () => {
      const file = wordFile("Wexcombe Hall hire rules.docx", RULES);
      await opened(file, tracked);
      editBody(file, replaced("by the day.", "by the day.[^1]"));
      writeNotes(file, () => ["[^1]: Bookings close a week ahead.", ""]);
      expect((await runAo(["save", file], {})).exit).toBe(0);
      const hire =
        /<w:p[ >](?:(?!<\/w:p>)[\s\S])*?by the day\.[\s\S]*?<\/w:p>/u.exec(mainXml(file))?.[0] ??
        "";
      // The mark right after the words, in the reference style, an insertion when tracked.
      expect(hire.indexOf("by the day.")).toBeLessThan(hire.indexOf("<w:footnoteReference"));
      expect(hire).toMatch(
        /<w:rStyle w:val="FootnoteReference"\/><\/w:rPr><w:footnoteReference w:id="1"\/>/u,
      );
      expect(/<w:ins [^>]*><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/u.test(hire)).toBe(
        tracked,
      );
      const notes = partText(file, "/word/footnotes.xml");
      expect(notes).toContain('<w:footnote w:type="separator" w:id="-1">');
      expect(notes).toContain('<w:footnote w:type="continuationSeparator" w:id="0">');
      const own = /<w:footnote w:id="1">[\s\S]*?<\/w:footnote>/u.exec(notes)?.[0] ?? "";
      expect(own).toContain('<w:pStyle w:val="FootnoteText"/>');
      expect(own).toContain("<w:footnoteRef/>");
      expect(paras(own)[0]).toMatchObject({ words: " Bookings close a week ahead.", ins: tracked });
      const styles = partText(file, "/word/styles.xml");
      expect(styles).toContain('w:styleId="FootnoteText"');
      expect(styles).toContain('w:styleId="FootnoteReference"');
      expect(partText(file, "/word/settings.xml")).toContain(
        '<w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>',
      );
      // The folder shows the note as it was written.
      expect(bodyLines(file).some((l) => l.endsWith("The hall is hired by the day.[^1]"))).toBe(
        true,
      );
      expect(
        notesLines(file).some((l) =>
          /^\{[0-9a-z]{6}\} \[\^1\]: Bookings close a week ahead\.$/u.test(l),
        ),
      ).toBe(true);
    });

  for (const tracked of [false, true])
    it(`is added between the two of a file that has them, the note after it numbered on${tracked ? ", tracked" : ""}`, async () => {
      const file = twoNotes();
      await opened(file, tracked);
      editBody(file, replaced("after use.", "after use.[^3]"));
      writeNotes(file, added("[^3]: The store is behind the stage."));
      expect((await runAo(["save", file], {})).exit).toBe(0);
      const body = mainXml(file);
      expect(paraWith(body, "by the day")?.refs).toEqual(["f1"]);
      expect(paraWith(body, "after use")?.refs).toEqual(["f3"]);
      expect(paraWith(body, "caretaker")?.refs).toEqual(["f2"]);
      // Each reference names its own note, which Word reads by its id.
      const notes = partText(file, "/word/footnotes.xml");
      const words = (ref: string | undefined): string =>
        paras(
          new RegExp(`<w:footnote w:id="${ref?.slice(1) ?? ""}">[\\s\\S]*?</w:footnote>`, "u").exec(
            notes,
          )?.[0] ?? "",
        )[0]?.words ?? "";
      expect(
        ["by the day", "after use", "caretaker"].map((w) => words(paraWith(body, w)?.refs[0])),
      ).toEqual([
        " Bookings close a week ahead.",
        " The store is behind the stage.",
        " Ask the caretaker for a spare.",
      ]);
      // Numbers follow the body: the new note is the second, the old second the third, and notes.md lists them so, a
      // tracked one with its pending insertion's ↳ lines under it.
      expect(bodyLines(file).some((l) => l.endsWith("after use.[^2]"))).toBe(true);
      expect(bodyLines(file).some((l) => l.endsWith("to the caretaker.[^3]"))).toBe(true);
      const noteLines = notesLines(file).filter((l) => !l.trimStart().startsWith("↳"));
      expect(noteLines.map((l) => l.replace(/^\{[0-9a-z]{6}\} /u, ""))).toEqual([
        "[^1]: Bookings close a week ahead.",
        "[^2]: The store is behind the stage.",
        "[^3]: Ask the caretaker for a spare.",
        "",
      ]);
    });

  for (const tracked of [false, true])
    it(`is an endnote written [^e1]${tracked ? ", tracked" : ""}`, async () => {
      const file = wordFile("Wexcombe Hall hire rules.docx", RULES);
      await opened(file, tracked);
      editBody(file, replaced("after use.", "after use.[^e1]"));
      writeNotes(file, () => ["[^e1]: Heating is paid by the hour.", ""]);
      expect((await runAo(["save", file], {})).exit).toBe(0);
      expect(paraWith(mainXml(file), "after use")?.refs).toEqual(["e1"]);
      const notes = paras(partText(file, "/word/endnotes.xml"));
      expect(notes.map((x) => x.words)).toEqual(["", "", " Heating is paid by the hour."]);
      expect(notes[2]?.ins).toBe(tracked);
      expect(partText(file, "/word/styles.xml")).toContain('w:styleId="EndnoteText"');
      expect(partText(file, "/word/settings.xml")).toContain(
        '<w:endnotePr><w:endnote w:id="-1"/><w:endnote w:id="0"/></w:endnotePr>',
      );
      expect(bodyLines(file).some((l) => l.endsWith("after use.[^e1]"))).toBe(true);
    });
});

describe("a note in notes.md", () => {
  for (const tracked of [false, true])
    it(`edits as a line's words, and its line deleted deletes the note and its mark${tracked ? ", tracked" : ""}`, async () => {
      const file = twoNotes();
      await opened(file, tracked);
      writeNotes(file, (lines) =>
        lines
          .filter((l) => !l.includes("for a spare."))
          .map((l) => l.replace("a week ahead.", "a week ahead, by noon.")),
      );
      expect((await runAo(["save", file], {})).exit).toBe(0);
      const notes = paras(partText(file, "/word/footnotes.xml"));
      const keys = paraWith(mainXml(file), "caretaker");
      if (tracked) {
        // The mark struck, its note kept until the deletion is decided, as Word records a deleted note.
        expect(keys).toMatchObject({ refs: ["f2"], del: true });
        expect(notes.map((x) => x.words)).toEqual([
          "",
          "",
          " Bookings close a week ahead, by noon.",
          " Ask the caretaker for a spare.",
        ]);
        expect(notes[2]?.ins).toBe(true);
      } else {
        expect(keys?.refs).toEqual([]);
        expect(notes.map((x) => x.words)).toEqual([
          "",
          "",
          " Bookings close a week ahead, by noon.",
        ]);
      }
      expect(notesLines(file).some((l) => l.includes("for a spare."))).toBe(false);
    });
});

describe("a Word file with notes and multi-level lists", () => {
  for (const tracked of [false, true])
    it(`keeps its notes parts, lists, styles and settings through a save of other words${tracked ? ", tracked" : ""}`, async () => {
      const item = (t: string, lvl: number): string =>
        `<w:p><w:pPr><w:numPr><w:ilvl w:val="${lvl}"/><w:numId w:val="10"/></w:numPr></w:pPr><w:r><w:t>${t}</w:t></w:r></w:p>`;
      const file = wordMadeFile(
        "Wexcombe Hall rules as made.docx",
        [
          p("The hall is hired by the day.", noteRef("footnote", 1)),
          p("Chairs are stacked after use.", noteRef("endnote", 1)),
          item("Hire", 0),
          item("Each booking has a number.", 1),
          item("Keys", 0),
        ].join(""),
        {
          footnotes: ["Bookings close a week ahead."],
          endnotes: ["Heating is paid by the hour."],
          numbering: {
            abstracts: `<w:abstractNum w:abstractNumId="10"><w:multiLevelType w:val="multilevel"/>${level(0, "R%1", 567, 567)}${level(1, "R%1.%2", 1134, 567)}</w:abstractNum>`,
            nums: '<w:num w:numId="10"><w:abstractNumId w:val="10"/></w:num>',
          },
        },
      );
      const parts = [
        "/word/footnotes.xml",
        "/word/endnotes.xml",
        "/word/numbering.xml",
        "/word/settings.xml",
        "/word/styles.xml",
      ];
      const was = parts.map((n) => partText(file, n));
      await opened(file, tracked);
      expect(bodyLines(file).some((l) => l.endsWith("- ⟨R1.1⟩ Each booking has a number."))).toBe(
        true,
      );
      editBody(file, replaced("Chairs are stacked", "Chairs are always stacked"));
      expect((await runAo(["save", file], {})).exit).toBe(0);
      expect(parts.map((n) => partText(file, n))).toEqual(was);
    });
});
