// styles.md's "Set by hand:" line is ao's own list of the body's words formatted apart from their style: a save writes
// it anew from the body, so an edit of it is no refusal; the receipt says why it changes nothing.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** The line for one bold word on line 1, whatever it says of the word. */
const OWN = /^Set by hand: line 1 .*\bbold\b.*$/mu;

it("an edit of the Set by hand line saves, with a note that the line is ao's own and written anew", async () => {
  const file = wordFile(
    "Dues.docx",
    '<w:p><w:r><w:t xml:space="preserve">The fee is </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>40</w:t></w:r><w:r><w:t xml:space="preserve"> a year.</w:t></w:r></w:p>',
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const styles = join(`${file}.ao`, "styles.md");
  const had = readFileSync(styles, "utf8");
  expect(had).toMatch(OWN);
  editBody(file, (lines) => lines.map((l) => l.replace("**40** a year", "**45** a year")));
  writeFileSync(styles, had.replace(OWN, "Set by hand: nothing"));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).toContain(
    `styles.md line ${had.split("\n").findIndex((l) => l.startsWith("Set by hand:")) + 1}: the "Set by hand:" line is ao's own list`,
  );
  expect(readFileSync(styles, "utf8")).toMatch(OWN);
});
