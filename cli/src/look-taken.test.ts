// A save names the look words new lines took and their lines did not write: a new line takes the usual hand-set
// look of its style's lines, such as a cover's centring, which would otherwise show only in the folder after the save.
// A line that writes its look, or names the line it copies, is not named.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const centred = (text: string): string =>
  `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const COVER = [centred("Annual report"), centred("Parks committee"), centred("June")].join("");

describe("new lines' look words they did not write", () => {
  it("are named in one note, with their lines, and lines that write their look are not", async () => {
    const file = wordFile("Report.docx", COVER);
    await runAo(["open", file], {});
    const like = /^\{([0-9a-z]{6})\}/u.exec(bodyLines(file)[0] ?? "")?.[1] ?? "";
    editBody(file, (ls) => [
      ...ls.filter((l) => l !== ""),
      "[12 pt after] The year in brief.",
      "[12 pt after] Three parks reopened.",
      "[12 pt after · centered] Budget.",
      `[like {${like}}] Contents.`,
      "",
    ]);
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    const note = saved.text
      .split("\n")
      .filter((l) => l.includes("took look words you did not write"));
    expect(note).toHaveLength(1);
    expect(note[0]).toContain("[centered] on body.md lines 4-5");
    expect(note[0]).not.toMatch(/lines? [^.]*\b[67]\b/u);
  });
});
