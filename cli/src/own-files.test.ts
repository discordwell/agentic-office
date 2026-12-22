// What an agent writes in files of its own in a Word file's folder is in the saved document: a new file in body/ where
// its name sorts, the whole text written again in body.md once the files in body/ are gone, a header.md and a
// footer.md; any other file is named with where its words go, and nothing closes over it.
import { existsSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { inFolderOrder } from "@agentic-office/service/folder";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyFiles, removeCopies, written } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const entry = (n: number): string =>
  `Entry ${n} of the ferry log gives the hour, the tide and the number of boats at the slip, and who was on watch.`;
const part = (title: string, from: number): string =>
  [
    `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>${title}</w:t></w:r></w:p>`,
    ...[...Array(80).keys()].map((k) => `<w:p><w:r><w:t>${entry(from + k)}</w:t></w:r></w:p>`),
  ].join("");
const at = (file: string, path: string): string => join(`${file}.ao`, path);

/** A log of two parts, long enough for a file of body/ each. */
async function log(...flags: string[]): Promise<{ readonly file: string; readonly parts: string[] }> {
  const file = wordFile("Ferry log.docx", part("Spring", 100) + part("Autumn", 200));
  await runAo(["open", file, ...flags], {});
  const parts = bodyFiles(file).sort(inFolderOrder);
  expect(parts).toEqual(["body/01-spring.md", "body/02-autumn.md"]);
  return { file, parts };
}
/** The text as the folder holds it after the save, a line each, with no anchors. */
const textNow = (file: string): string[] =>
  bodyFiles(file)
    .sort(inFolderOrder)
    .flatMap((f) => readFileSync(at(file, f), "utf8").split("\n").filter((l) => l !== ""))
    .map((l) => l.replace(/^\{[0-9a-z]{6}\} ?/u, "").replace(/^\[[^\]]*\] /u, ""));

describe("a Word folder's files of an agent's own", () => {
  for (const [name, before, after] of [
    ["body/03-winter.md", entry(279), undefined],
    ["body/01a-winter.md", entry(179), "# Autumn"],
    ["body/00-winter.md", undefined, "# Spring"],
  ] as const)
    it(`puts the lines of ${name} where its name sorts`, async () => {
      const { file } = await log();
      writeFileSync(at(file, name), "# Winter\nThe ferry is laid up.\n");
      const saved = await runAo(["save", file], {});
      expect(saved.exit, saved.text).toBe(0);
      expect(saved.text).toContain(`among the files of the text: ${name}.`);
      const text = textNow(file);
      const k = text.indexOf("# Winter");
      expect(text[k + 1]).toBe("The ferry is laid up.");
      if (before !== undefined) expect(text[k - 1]).toBe(before);
      if (after !== undefined) expect(text[k + 2]).toBe(after);
      expect(existsSync(at(file, name))).toBe(false);
    });

  it("tracks a new file's lines as it tracks any other", async () => {
    const { file } = await log("--track");
    writeFileSync(at(file, "body/03-winter.md"), "The ferry is laid up.\n");
    const saved = await runAo(["save", file, "--track"], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text.split("\n")[0]).toMatch(/1 change.*tracked/u);
  });

  it("reads body.md as the whole text once the files of body/ are gone", async () => {
    const { file, parts } = await log();
    const whole = parts.map((f) => readFileSync(at(file, f), "utf8")).join("");
    for (const f of parts) rmSync(at(file, f));
    writeFileSync(at(file, "body.md"), whole.replace(entry(203), "Entry 203 was lost at sea."));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text.split("\n")[0]).toMatch(/^Saved Ferry log\.docx: 1 change,/u);
    expect(textNow(file)).toContain("Entry 203 was lost at sea.");
    expect(textNow(file)).toContain(entry(279));
  });

  it("reads header.md and footer.md as the first section's", async () => {
    const file = wordFile("Ferry log.docx", `<w:p><w:r><w:t>${entry(100)}</w:t></w:r></w:p>`);
    await runAo(["open", file], {});
    writeFileSync(at(file, "header.md"), "Kept at the slip\n");
    writeFileSync(at(file, "footer.md"), "Page ⟦field PAGE⟧\n");
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    const running = readFileSync(at(file, "header-footer.md"), "utf8");
    expect(running).toMatch(/\[section 1 · header[^\]]*\] Kept at the slip/u);
    expect(running).toMatch(/\[section 1 · footer[^\]]*\] Page ⟦field PAGE/u);
  });

  it("names any other file, with where its words go, and closes nothing over it", async () => {
    const { file } = await log();
    writeFileSync(at(file, "comments.md"), "Ask who was on watch.\n");
    const saved = await runAo(["save", file, "--close"], {});
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain("Not read: comments.md, no file of this folder");
    expect(saved.text).toContain('↳ comment on "the words": your comment');
    expect(existsSync(at(file, "comments.md"))).toBe(true);
  });
});

describe("a file of an agent's own in a deck's or a PDF's folder", () => {
  it("is named by the save, with where its words go", async () => {
    const deck = join(dirname(written("Ferries.txt", new Uint8Array())), "Ferries.pptx");
    await runAo(["new", deck], { PATH: "" });
    writeFileSync(at(deck, "notes.md"), "Welcome the crew.\n");
    const saved = await runAo(["save", deck], { PATH: "" });
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain("Not read: notes.md, no file of this folder");
    expect(saved.text).toContain("Write a slide's speaker notes in its own file");
    expect(readFileSync(at(deck, "notes.md"), "utf8")).toBe("Welcome the crew.\n");
  });
});
