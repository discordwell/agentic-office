// A page's number typed in a header's or footer's line as a word or a sign of another program's is the field that counts
// the pages, where the words stood the same on every page.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

it.each([
  ["Page X of Y", "Page <PAGE> of <NUMPAGES>"],
  ["Seite 1 von 3", "Seite <PAGE> von <NUMPAGES>"],
  ["Page &P / {{total_pages}}", "Page <PAGE> / <NUMPAGES>"],
  ["Buoys 1 of 3, Notes & Plans", "Buoys 1 of 3, Notes & Plans"],
])("%s in a footer reads %s", async (typed, shows) => {
  const file = wordFile("Buoys.docx", `<w:p><w:r><w:t>The buoys are laid in April.</w:t></w:r></w:p>`);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const path = `${file}.ao/header-footer.md`;
  writeFileSync(path, `[section 1 · footer] ${typed}\n`);
  const { exit, text } = await runAo(["save", file], {});
  expect(exit, text).toBe(0);
  const line = readFileSync(path, "utf8").trim().replace(/^\{\w+\} \[[^\]]*\] /u, "");
  expect(line.replace(/⟦field (\w+)[^⟧]*⟧/gu, "<$1>")).toBe(shows);
});
