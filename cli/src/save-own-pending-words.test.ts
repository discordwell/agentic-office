// Words of the agent's own pending change, typed over by one replacement in the text's line and in the ↳ line under it:
// the save writes them, and says nothing of a line put back.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyFiles, removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** One replacement in every line of the text's files. */
const everywhere = (file: string, from: string, to: string): void => {
  for (const p of bodyFiles(file)) {
    const path = join(`${file}.ao`, p);
    writeFileSync(path, readFileSync(path, "utf8").replaceAll(from, to));
  }
};

it("writes words typed over in the line and in its pending change alike, and names no line put back", async () => {
  const file = wordFile("Slip rules.docx", para("The slip opens on 2 May 2031.") + para("Ask the keeper for the key."));
  await runAo(["open", file, "--track", "--author", "Ines Ode"], {});
  everywhere(file, "2 May 2031", "9 May 2031");
  await runAo(["save", file, "--track", "--author", "Ines Ode"], {});
  const lines = (): string => bodyFiles(file).map((p) => readFileSync(join(`${file}.ao`, p), "utf8")).join("\n");
  expect(lines()).toMatch(/↳ your pending insertion, .*"9"/u);
  const pending = /↳ your pending insertion, (.*): "9"/u.exec(lines())?.[1] ?? "";
  for (const p of bodyFiles(file)) {
    const path = join(`${file}.ao`, p);
    writeFileSync(path, readFileSync(path, "utf8").replace("The slip opens on 9 May", "The slip opens on 16 May").replace(`insertion, ${pending}: "9"`, `insertion, ${pending}: "16"`));
  }
  const saved = await runAo(["save", file, "--track", "--author", "Ines Ode"], {});
  expect(saved.text).toMatch(/^Saved Slip rules\.docx: 1 change/u);
  expect(saved.text).not.toContain("puts back");
  expect(saved.exit).toBe(0);
  expect(lines()).toContain('"16"');
});

it("still names a pending change's line that was typed over alone", async () => {
  const file = wordFile("Slip rules.docx", para("The slip opens on 2 May 2031."));
  await runAo(["open", file, "--track", "--author", "Ines Ode"], {});
  everywhere(file, "2 May 2031", "9 May 2031");
  await runAo(["save", file, "--track", "--author", "Ines Ode"], {});
  everywhere(file, ': "9"', ': "16"');
  const saved = await runAo(["save", file, "--track", "--author", "Ines Ode"], {});
  expect(saved.text).toContain('your line has "16" where the document has "9"');
  expect(saved.exit).toBe(1);
});
