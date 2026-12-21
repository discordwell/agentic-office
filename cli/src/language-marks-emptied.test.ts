// styles.md's also marked item emptied, or written, on a file whose styles and runs hold no language besides the
// document's: an empty item asks for nothing, so the save says no change was needed, as it does of any line the file
// already holds; an item that names a mark is refused saying this file has none. A refusal of the item quotes this
// file's own marks, not a set example.
import { chmodSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (text: string, lang: string): string =>
  `<w:r><w:rPr><w:lang w:val="${lang}"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (...runs: string[]): string => `<w:p>${runs.join("")}</w:p>`;

/** styles.md's properties line rewritten by `edit`. */
function editLine(file: string, edit: (line: string) => string): void {
  const path = join(`${file}.ao`, "styles.md");
  chmodSync(path, 0o644);
  const text = readFileSync(path, "utf8");
  writeFileSync(
    path,
    text
      .split("\n")
      .map((l) => (l.startsWith("File properties: ") ? edit(l) : l))
      .join("\n"),
  );
}

const oneLanguage = (): string =>
  wordFile("Quorrin.docx", para(run("Quorrin boxes go out at noon.", "en-US")));

describe("also marked on a file marked with no other language", () => {
  it("is taken emptied: the save says no change was needed", async () => {
    const file = oneLanguage();
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const bytes = readFileSync(file);
    editLine(file, (l) => `${l} · also marked ""`);
    const saved = await runAo(["save", file], {});
    expect(saved.text).not.toContain("Not saved");
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text).toContain("no change was needed");
    expect(readFileSync(file).equals(bytes)).toBe(true);
  });

  it("is refused naming a mark, saying the file has none and what to write", async () => {
    const file = oneLanguage();
    await runAo(["open", file], {});
    editLine(file, (l) => `${l} · also marked "it-IT (2 runs)"`);
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain(
      "and this file has none: take the item out of the line, or empty its quotes.",
    );
  });
});

describe("a refusal of also marked", () => {
  it("quotes this file's own marks", async () => {
    const file = wordFile(
      "Varrow.docx",
      [
        para(run("Varrow boxes go out at noon.", "it-IT")),
        para(run("Lids stay on.", "nl-NL"), run(" Tape them twice.", "nl-NL")),
      ].join(""),
    );
    await runAo(["open", file], {});
    editLine(file, (l) => l.replace(/also marked "[^"]*"/u, 'also marked "it-IT (3 runs)"'));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain(
      'besides the document\'s, in this file "it-IT (1 run), nl-NL (2 runs)": to set those',
    );
    expect(saved.text).not.toContain("7 runs");
  });
});
