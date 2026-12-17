// The folder's body files over a session: a save that takes the body past one file's size, or under it, lays it out
// as an open of the saved file does, and its receipt names the file no longer there; an undo after it keeps the files
// the agent works in.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyFiles, bodyLines, copied, editBody, inserted, removeCopies } from "./testing/files.ts";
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

/** The body files an open of a copy of the file lays out. */
async function reopenedFiles(file: string): Promise<string[]> {
  const copy = copied(file, "Schedule.docx");
  await runAo(["open", copy], {});
  return bodyFiles(copy);
}

describe("the folder's body files over a session", () => {
  it("are split as an open of the saved file splits them when a save takes the body past one file's size, and an undo keeps them", async () => {
    const file = wordFile("Schedule.docx", sections(50));
    await runAo(["open", file], {});
    expect(bodyFiles(file)).toEqual(["body.md"]);
    editBody(file, inserted(words(149), ...MORE));
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    expect(saved.text).toContain("No longer in the folder: body.md.");
    const split = bodyFiles(file);
    expect(split.length).toBeGreaterThan(1);
    expect(split).toEqual(await reopenedFiles(file));
    expect(bodyLines(file).filter((l) => l.includes(words(929)))).toHaveLength(1);
    expect((await runAo(["undo", file], {})).exit).toBe(0);
    expect(bodyFiles(file)).toEqual(split);
  });

  it("are joined as an open of the saved file joins them when a save takes the body under one file's size", async () => {
    const file = wordFile("Schedule.docx", sections(70));
    await runAo(["open", file], {});
    const before = bodyFiles(file);
    expect(before.length).toBeGreaterThan(1);
    editBody(file, (lines) => lines.filter((l) => !/Item 1[0-6]\d of/u.test(l)));
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    expect(bodyFiles(file)).toEqual(["body.md"]);
    expect(bodyFiles(file)).toEqual(await reopenedFiles(file));
  });
});
