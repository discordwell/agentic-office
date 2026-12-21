// A save that writes one file and refuses body lines it could not read as lines keeps each of them in body.md, at the
// place and in the words the agent wrote, and the blocks they name stay in the file: a second save with no edit
// writes none of the lines that follow over them.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const END = "[Letter portrait · margins 72 pt] ⟦end of the document⟧";
const NOT_WRITTEN = "Not written, and left in your files as you wrote them:";

const at = (file: string, name: string): string => join(`${file}.ao`, name);
const linesOf = (file: string, name: string): string[] =>
  readFileSync(at(file, name), "utf8")
    .split("\n")
    .filter((l) => l.trim() !== "");
/** Each paragraph's words in a part of the file, its main part when none is named, in order. */
const paragraphs = (file: string, part?: string): string[] =>
  mainXml(file, part)
    .split("</w:p>")
    .map((p) => [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu)].map((m) => m[1]).join(""))
    .filter((t) => t !== "");

it("keeps body lines refused as unreadable in place beside a saved footer edit", async () => {
  const file = written("bell notice.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  const letter = [
    "To the ringers of the north tower,",
    "Rope practice moves to the vestry.",
    "With thanks, the tower captain",
  ];
  writeFileSync(at(file, "body.md"), `${[...letter, END].join("\n")}\n`);
  writeFileSync(at(file, "header-footer.md"), "[section 1 · footer] Bell loft bulletin\n");
  expect((await runAo(["save", file], {})).exit).toBe(0);
  const anchors = linesOf(file, "body.md").flatMap((l) => /^\{[0-9a-z]{6}\}/u.exec(l)?.[0] ?? []);
  expect(anchors).toHaveLength(3);
  // No space after each anchor: the parser reads none of the three as its block's line.
  const wrote = [
    ...letter.map((l, k) => `${anchors[k] ?? ""}${l}`),
    "[Letter portrait · margins 72 pt] ⟦section break · next page⟧",
    "To the ringers of the south tower,",
    "Rope practice moves to the crypt.",
    "With thanks, the tower captain",
    END,
  ];
  writeFileSync(at(file, "body.md"), `${wrote.join("\n")}\n`);
  const footer = linesOf(file, "header-footer.md")[0] ?? "";
  writeFileSync(at(file, "header-footer.md"), `${footer.replace("bulletin", "bulletin, spring")}\n`);
  const saved = await runAo(["save", file], {});
  expect(saved.text).toContain(NOT_WRITTEN);
  expect(paragraphs(file, "word/footer1.xml")).toEqual(["Bell loft bulletin, spring"]);
  expect(linesOf(file, "body.md")).toEqual(wrote);
  expect(paragraphs(file)).toEqual(letter);
  await runAo(["save", file], {});
  expect(paragraphs(file)).toEqual(letter);
});
