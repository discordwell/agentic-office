// New notes of a line a save does not write. A note is typed as its [^N] in a body line and its words on a notes.md
// line, so the two are saved together or wait together: the words stay in notes.md with their mark, under a number no
// note of the saved file has, the receipt names them, and the save that writes the line makes the notes.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { noteRef, wordMadeFile } from "./testing/word-notes.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const p = (...runs: string[]): string =>
  `<w:p>${runs.map((r) => (r.startsWith("<") ? r : `<w:r><w:t xml:space="preserve">${r}</w:t></w:r>`)).join("")}</w:p>`;
const notesFile = (file: string): string => join(`${file}.ao`, "notes.md");
const attached = (l: string): boolean => l.trimStart().startsWith("↳");
const notesText = (file: string): string[] =>
  existsSync(notesFile(file)) ? readFileSync(notesFile(file), "utf8").split("\n") : [];
const notes = (file: string): string[] =>
  notesText(file).filter((l) => l !== "" && !attached(l));
const addNotes = (file: string, ...lines: string[]): void =>
  writeFileSync(notesFile(file), [...notes(file), ...lines, ""].join("\n"));
const edited =
  (...pairs: (readonly [string, string])[]) =>
  (lines: string[]): string[] =>
    lines.map((l) => pairs.reduce((x, [from, to]) => x.replace(from, to), l));
const save = async (file: string): Promise<{ exit: number; text: string }> => {
  const r = await runAo(["save", file], {});
  return { exit: r.exit, text: r.text };
};

/** The words of the notes a line's marks name, in order, as the folder shows them. */
function notesOn(file: string, words: string): (string | undefined)[] {
  const line = bodyLines(file).filter((l) => l.includes(words) && !attached(l));
  expect(line).toHaveLength(1);
  return [...(line[0] ?? "").matchAll(/\[\^e?\d+\]/gu)].map((m) =>
    notes(file)
      .find((l) => l.replace(/^\{\w{6}\} /u, "").startsWith(`${m[0]}:`))
      ?.replace(/^.*?\]: /u, ""),
  );
}

const FERRY = [
  p("The ferry left at six."),
  p("The crew was paid on Friday. The mate was paid on Monday."),
  p("The hull was tarred in spring."),
].join("");
/** A ↳ line under the crew's paragraph that quotes words of another one, which a save refuses with that paragraph. */
const WRONG = '↳ comment on "The ferry left": Which ferry?';

for (const tracked of [false, true])
  describe(`the new notes of a line a save does not write${tracked ? ", tracked" : ""}`, () => {
    const opened = async (file: string): Promise<string> => {
      await runAo(["open", file, ...(tracked ? ["--track"] : [])], {});
      return file;
    };

    it("stay in notes.md with their marks, told in the receipt, and are made by the save that writes the line", async () => {
      const file = await opened(wordFile("Ferry log.docx", FERRY));
      editBody(
        file,
        edited(
          ["at six.", "at six.[^1]"],
          ["on Friday.", "on Friday.[^2]"],
          ["on Monday.", "on Monday.[^3]"],
          ["in spring.", "in spring.[^4]"],
        ),
      );
      editBody(file, inserted("The crew was paid", WRONG));
      addNotes(
        file,
        "[^1]: Harbour book, page 3.",
        "[^2]: Pay sheet, week 9.",
        "[^3]: Pay sheet, week 10.",
        "[^4]: Yard bill, April.",
      );
      const first = await save(file);
      expect(first.text).toContain("Not written, and left in your files as you wrote them:");
      expect(notesOn(file, "The crew was paid")).toEqual([
        "Pay sheet, week 9.",
        "Pay sheet, week 10.",
      ]);
      expect(notesOn(file, "The hull was tarred")).toEqual(["Yard bill, April."]);
      const at = notesText(file).findIndex((l) => l.includes("Pay sheet, week 9.")) + 1;
      expect(first.text).toMatch(new RegExp(`left as you wrote them[^\\n]*notes\\.md lines? ${at}`, "u"));

      editBody(file, (ls) => ls.filter((l) => l !== WRONG));
      const second = await save(file);
      expect(second.exit, second.text).toBe(0);
      expect(notes(file).map((l) => l.replace(/^\{\w{6}\} /u, ""))).toEqual([
        "[^1]: Harbour book, page 3.",
        "[^2]: Pay sheet, week 9.",
        "[^3]: Pay sheet, week 10.",
        "[^4]: Yard bill, April.",
      ]);
      expect(notesOn(file, "The crew was paid")).toEqual([
        "Pay sheet, week 9.",
        "Pay sheet, week 10.",
      ]);
    });

    it("stay when the line is a new one", async () => {
      const file = await opened(wordFile("Ferry log.docx", FERRY));
      editBody(file, edited(["at six.", "at six.[^1]"]));
      editBody(file, inserted("The crew was paid", "The cook was paid in fish.[^2]", WRONG));
      addNotes(file, "[^1]: Harbour book, page 3.", "[^2]: Galley book.");
      await save(file);
      expect(notesOn(file, "The cook was paid")).toEqual(["Galley book."]);
      expect(notesOn(file, "The ferry left")).toEqual(["Harbour book, page 3."]);
    });

    it("leave a mark the line had naming its own note, whatever number that note has now", async () => {
      const file = await opened(
        wordMadeFile(
          "Ferry log with a note.docx",
          [
            p("The ferry left at six."),
            p("The crew was paid on Friday.", noteRef("footnote", 1), " The mate was paid."),
          ].join(""),
          { footnotes: ["Pay sheet, week 9."] },
        ),
      );
      editBody(file, edited(["at six.", "at six.[^2]"], ["mate was paid.", "mate was paid late."]));
      editBody(file, inserted("The crew was paid", WRONG));
      addNotes(file, "[^2]: Harbour book, page 3.");
      await save(file);
      expect(notesOn(file, "The crew was paid")).toEqual(["Pay sheet, week 9."]);
      editBody(file, (ls) => ls.filter((l) => l !== WRONG));
      const second = await save(file);
      expect(second.exit, second.text).toBe(0);
      expect(notesOn(file, "The mate was paid late.")).toEqual(["Pay sheet, week 9."]);
    });
  });
