// The folder keeps its body files for the session: a save that takes the body past one file's size, or under it, and
// an undo after it lay nothing out anew, so the agent's next command finds the files it was editing.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyFiles, bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const heading = (text: string): string =>
  `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const words = (k: number): string =>
  `Item ${k} of the schedule sets out what the parties agreed for the month, and who answers for it.`;
/** Two sections of `n` paragraphs each, about 100 characters a line. */
const sections = (n: number): string =>
  [1, 2]
    .map((s) =>
      [heading(`Part ${s}`), ...[...Array(n).keys()].map((k) => para(words(s * 100 + k)))].join(""),
    )
    .join("");
/** Lines enough to take a body past one file's 12,000 characters. */
const MORE = [...Array(30).keys()].map((k) => words(900 + k));

describe("the folder's body files over a session", () => {
  it("stay the same files when a save takes the body past one file's size, and after an undo", async () => {
    const file = wordFile("Schedule.docx", sections(50));
    await runAo(["open", file], {});
    expect(bodyFiles(file)).toEqual(["body.md"]);
    editBody(file, inserted(words(149), ...MORE));
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    expect(saved.text).not.toContain("Removed");
    expect(bodyFiles(file)).toEqual(["body.md"]);
    expect(bodyLines(file).filter((l) => l.includes(words(929)))).toHaveLength(1);
    expect((await runAo(["undo", file], {})).exit).toBe(0);
    expect(bodyFiles(file)).toEqual(["body.md"]);
  });

  it("stay the same files when a save takes the body under one file's size", async () => {
    const file = wordFile("Schedule.docx", sections(70));
    await runAo(["open", file], {});
    const before = bodyFiles(file);
    expect(before.length).toBeGreaterThan(1);
    editBody(file, (lines) => lines.filter((l) => !/Item 1[0-6]\d of/u.test(l)));
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    expect(bodyFiles(file)).toEqual(before);
  });
});
