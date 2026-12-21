// A close names the other files of the same folder that are still open: one whose `.ao` folder is there, one whose
// `.pages` folder a look drew. A file opened only to read is the one left behind most, since the work was on
// another file; the close of that other file is where the reminder can still be read. Nothing is said when nothing
// else is open, and no other file's folder is touched.
import { existsSync, mkdirSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

it("names the files still open beside the one it closed, and none when none is", async () => {
  const dir = dirname(written("seed.txt", new Uint8Array()));
  const [notes, talk, plan] = ["Tally notes.docx", "Tally talk.pptx", "Tally plan.pdf"].map((n) =>
    join(dir, n),
  ) as [string, string, string];
  expect((await runAo(["new", notes], NO_RENDERER)).exit).toBe(0);
  expect((await runAo(["new", talk], NO_RENDERER)).exit).toBe(0);
  writeFileSync(plan, "%PDF-1.4\n");
  mkdirSync(`${plan}.pages`);
  writeFileSync(join(`${plan}.pages`, "page-1.png"), "");

  const first = await runAo(["close", talk], NO_RENDERER);
  expect(first.exit, first.text).toBe(0);
  expect(first.text).toMatch(/^Closed: /u);
  expect(first.text).toContain(
    'Still open in this folder: "Tally notes.docx", "Tally plan.pdf" (its drawn pages): ao close each once its work is done.',
  );
  expect(existsSync(`${notes}.ao`)).toBe(true);
  expect(existsSync(`${plan}.pages`)).toBe(true);

  const second = await runAo(["close", plan], NO_RENDERER);
  expect(second.text).toContain('Still open in this folder: "Tally notes.docx": ao close it once');
  const last = await runAo(["close", notes], NO_RENDERER);
  expect(last.text).toMatch(/^Closed: /u);
  expect(last.text).not.toContain("Still open");
});
