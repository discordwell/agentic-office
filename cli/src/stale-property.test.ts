// A save that replaces words in the body, a header or a footer that a property of the file still holds says so in one
// line: the property quoted, the words, and styles.md's line to write it on. A small edit, a typo or "the" for "a",
// and a property the same save writes anew, say nothing.
import { chmodSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

/** Puts `to` for `from` in one of the folder's files. */
function edit(file: string, part: string, from: string, to: string): void {
  const path = join(`${file}.ao`, part);
  chmodSync(path, 0o644);
  const text = readFileSync(path, "utf8");
  expect(text, `${part} holds "${from}"`).toContain(from);
  writeFileSync(path, text.replace(from, to));
}

/** styles.md's line of the file's properties, counted from 1. */
const propertiesLine = (file: string): number =>
  readFileSync(join(`${file}.ao`, "styles.md"), "utf8")
    .split("\n")
    .findIndex((l) => l.startsWith("File properties: ")) + 1;

const stale = (receipt: string): string[] =>
  receipt.split("\n").filter((l) => l.includes(" still reads "));

const tally = (title: string, lines: readonly string[]): string =>
  wordFile("Quillmere tally.docx", lines.map(para).join(""), undefined, title);

describe("a property that still holds words a save replaced", () => {
  it("is named with the words and styles.md's line to change it on", async () => {
    const file = tally("Quillmere tally, 12 May 2032", [
      "Quillmere tally of 12 May 2032",
      "Forty nests on the north bank.",
    ]);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const line = propertiesLine(file);
    edit(file, "body.md", "of 12 May 2032", "of 9 June 2032");
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text).toContain("Proven unchanged: every other block");
    expect(stale(saved.text)).toEqual([
      `The file's title still reads "Quillmere tally, 12 May 2032", with "12 May", which this save replaced in body.md line 1: to change the title too, write its new words between its quotes on styles.md line ${line}.`,
    ]);
  });

  it("is named for words a header held", async () => {
    const file = wordFile(
      "Quillmere tally.docx",
      para("Forty nests on the north bank."),
      para("By Ulvar Brisk"),
      "Quillmere tally",
      { author: "Ulvar Brisk" },
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    edit(file, "header-footer.md", "By Ulvar Brisk", "By Ysolt Fenn");
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    const said = stale(saved.text);
    expect(said).toHaveLength(1);
    expect(said[0]).toMatch(
      /^The file's author still reads "Ulvar Brisk", with "Ulvar Brisk", which this save replaced in header-footer\.md line \d+: /u,
    );
  });

  it("is named once with another that reads the same, and each replaced word once with its first place", async () => {
    const file = wordFile(
      "Quillmere tally.docx",
      ["By Ulvar Brisk", "Ask Ulvar Brisk for the key.", "Ulvar Brisk counts again in June."].map(para).join(""),
      undefined,
      "Quillmere tally",
      { author: "Ulvar Brisk", lastModifiedBy: "Ulvar Brisk" },
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const line = propertiesLine(file);
    edit(file, "body.md", "By Ulvar Brisk", "By Ysolt Fenn");
    edit(file, "body.md", "Ask Ulvar Brisk", "Ask Ysolt Fenn");
    edit(file, "body.md", "Ulvar Brisk counts", "Ysolt Fenn counts");
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    const said = saved.text.split("\n").filter((l) => l.includes(" still read"));
    expect(said).toEqual([
      `The file's author and last modified by still read "Ulvar Brisk", with "Ulvar Brisk", which this save replaced in body.md line 1 and 2 more places: to change the author and last modified by too, write their new words between their quotes on styles.md line ${line}.`,
    ]);
  });

  it("is not named when the same save writes the property anew", async () => {
    const file = tally("Quillmere tally, 12 May 2032", ["Quillmere tally of 12 May 2032"]);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    edit(file, "body.md", "of 12 May 2032", "of 9 June 2032");
    const title = 'title "Quillmere tally, ';
    edit(file, "styles.md", `${title}12 May 2032"`, `${title}9 June 2032"`);
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(stale(saved.text)).toEqual([]);
  });

  it("is not named for a typo put right, a short common word or a short number", async () => {
    const file = tally("Notes on the recieved samples of lane 2", [
      "Notes on the recieved samples, taken from the north bank of lane 2.",
    ]);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    edit(
      file,
      "body.md",
      "the recieved samples, taken from the north bank of lane 2",
      "a received samples, taken from a north bank of lane 3",
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text).toContain("recieved");
    expect(stale(saved.text)).toEqual([]);
  });
});
