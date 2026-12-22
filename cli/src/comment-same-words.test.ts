// Several threads under one line whose comments hold the same words, or one the words of another: a reply, a
// "resolved" and a comment line taken out each go to the thread their line's number names.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { para, run } from "./testing/toc.ts";
import { mainXml, withComments, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const SAID = ["Is it so?", "Is it so? Ask the club.", "Is it so?"];
/** The file's own ids of the comments, which ao's lines number #1 to #3. */
const IDS = [7, 2, 9];

const commented = (id: number, words: string): string =>
  `<w:commentRangeStart w:id="${id}"/>${run(words)}<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;

/** A line with the three threads of SAID on it, #1 to #3, opened. */
async function opened(): Promise<string> {
  const line = `<w:p>${["We pay ", "a fee ", "in May."].map((w, i) => commented(IDS[i] ?? 0, w)).join("")}</w:p>`;
  const file = wordFile("Dues.docx", `${line}${para("The end.")}`);
  withComments(
    file,
    SAID.map((t, i) => `<w:comment w:id="${IDS[i] ?? 0}" w:author="Agent" w:date="2026-03-02T09:00:00Z" w:initials="A">${para(t)}</w:comment>`).join(""),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  return file;
}

/** The file after a save of its body through `edit`, laid out again: its ↳ lines. */
async function after(edit: (lines: string[]) => string[]): Promise<{ readonly file: string; readonly under: string[] }> {
  const file = await opened();
  editBody(file, edit);
  const saved = await runAo(["save", file], {});
  expect(saved.text).not.toContain("Not saved");
  const under: string[] = [];
  editBody(file, (lines) => (under.push(...lines.filter((l) => l.includes("↳")).map((l) => l.trim())), lines));
  return { file, under };
}

it("answers the thread the reply's number names", async () => {
  const { under } = await after((lines) => lines.flatMap((l) => (l.includes("comment #3 ") ? [l, "  ↳ reply #3: Yes."] : [l])));
  expect(under).toHaveLength(4);
  expect(under[3]).toMatch(/^↳ reply #3 by .*: Yes\.$/u);
});

it("settles the thread whose line is turned to resolved", async () => {
  const { under } = await after((lines) => lines.map((l) => l.replace("comment #1 ", "resolved #1 ")));
  expect(under.map((l) => /^↳ (\w+ #\d)/u.exec(l)?.[1])).toEqual(["resolved #1", "comment #2", "comment #3"]);
});

it("deletes the thread whose line is taken out, and answers another in the same save", async () => {
  const { file, under } = await after((lines) =>
    lines.flatMap((l) => (l.includes("comment #1 ") ? [] : l.includes("comment #2 ") ? [l, "  ↳ reply #2: She did."] : [l])),
  );
  const xml = mainXml(file);
  expect(IDS.map((id) => xml.includes(`<w:commentRangeStart w:id="${id}"/>`))).toEqual([false, true, true]);
  // The threads left are numbered anew, so the one that was #2 is #1.
  expect(under).toHaveLength(3);
  expect(under[0]).toMatch(/^↳ comment #1 by .*: Is it so\? Ask the club\.$/u);
  expect(under[1]).toMatch(/^↳ reply #1 by .*: She did\.$/u);
});
