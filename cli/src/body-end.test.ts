// Tracked lines and a table after the body's last paragraph: each insert there takes a paragraph mark of its own, not
// the old last paragraph's, so Reject leaves no empty paragraph and the save passes its own check.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, reopenedLines, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (t: string): string => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;

describe("tracked, lines and a table after the body's last paragraph", () => {
  it.each([
    [
      "a heading, a table and a line",
      ["# Dates", "| When | Who |", "| March | Office |", "Roles."],
      3,
    ],
    ["a heading and a table", ["# Dates", "| When | Who |", "| March | Office |"], 2],
  ] as const)("%s are saved whole, and pass the file's own checks", async (_, added, changes) => {
    const file = wordFile("Plan.docx", para("Staff guide"));
    await runAo(["open", file, "--track"], {});
    editBody(file, (ls) => ls.flatMap((l) => (l.includes("Staff guide") ? [l, ...added] : [l])));
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, first: saved.text.split("\n")[0] }).toEqual({
      exit: 0,
      first: `Saved Plan.docx: ${changes} changes, tracked as "Agent".`,
    });
    // A new table's header row is bold on a shade, and its row line shows both: the words are what is saved whole.
    const words = (l: string): string => l.replace(/\[shaded [0-9A-F]{6}\] |\*\*/gu, "");
    const again = (await reopenedLines(file)).map(words);
    expect(added.filter((a) => !again.some((l) => l.endsWith(a)))).toEqual([]);
  });
});
