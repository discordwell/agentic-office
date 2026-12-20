// ao open of a Word file says that its folder stays beside the file until ao close removes it, a file opened only to
// read among them, so an agent that opens a second file to read it closes it too.
import { existsSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

it("says the folder stays beside the file until ao close removes it, for a file opened only to read too", async () => {
  const file = wordFile("Hut rota.docx", "<w:p><w:r><w:t>Doors shut at ten.</w:t></w:r></w:p>");
  const opened = await runAo(["open", file], {});
  expect(opened.exit).toBe(0);
  expect(opened.text.split("\n")[0]).toBe(
    `${file}.ao/ holds the document as text, beside the file until ao close removes it, for a file opened only to read too. Its guide, README.md, follows, then body.md.`,
  );
  expect((await runAo(["close", file], {})).exit).toBe(0);
  expect(existsSync(`${file}.ao`)).toBe(false);
});
