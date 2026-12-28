// A link or a reference typed in a note, a page header or a footer needs a bookmark on the paragraph it leads to, and
// that is in the body. A save where the body itself was left alone writes the bookmark there and says so.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { partText } from "./testing/word-notes.ts";
import { mainXml, wordFile, wordFileWithNotes } from "./testing/word.ts";

afterEach(removeCopies);

const BODY = `${para("Lofts", "Heading1")}${para("Keys hang in the porch.")}`;

async function saved(file: string, path: string, from: string, to: string): Promise<string> {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const at = join(`${file}.ao`, path);
  const text = readFileSync(at, "utf8");
  expect(text).toContain(from);
  writeFileSync(at, text.replace(from, to));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return out.text;
}

it("a link typed in a footnote leads to a heading of the body", async () => {
  const file = wordFileWithNotes("Boat rules.docx", BODY, ["Ask the boatman."]);
  const text = await saved(file, "notes.md", "Ask the boatman.", "Ask the boatman, see [the lofts](#lofts).");
  expect(mainXml(file)).toMatch(/<w:bookmarkStart [^>]*w:name="lofts"/u);
  expect(partText(file, "/word/footnotes.xml")).toContain('w:anchor="lofts"');
  expect(text).toContain('bookmark "lofts" put on this heading');
});

it("a link typed in a page header leads to a heading of the body", async () => {
  const file = wordFile("Boat rules.docx", BODY, para("Heron Rowers"));
  await saved(file, "header-footer.md", "Heron Rowers", "Heron Rowers, [the lofts](#lofts)");
  expect(mainXml(file)).toMatch(/<w:bookmarkStart [^>]*w:name="lofts"/u);
  expect(partText(file, "/word/header1.xml")).toContain('w:anchor="lofts"');
});
