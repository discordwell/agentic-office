// A comment line whose quoted words stand twice in its paragraph is refused with a longer quote that is found once,
// which saves as written; and the refused comment line is not told to write its paragraph's line in its place, when
// the paragraph stays and when the same save deletes it.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const ao = (...args: string[]): Promise<{ exit: number; text: string }> => runAo(args, { PATH: "" });
const TWICE = "The club may charge a late fee, and may charge a late fee again each month.";
const NOTE = '↳ comment on "charge a late fee": Is the second charge meant?';

/** A new Word file of two headings and three numbered items, saved and opened again; its body.md's path. */
async function rules(name: string, track: boolean): Promise<{ file: string; body: string }> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const body = join(`${file}.ao`, "body.md");
  writeFileSync(
    body,
    ["# Fees", "1. The club may charge a fee for each mooring.", `1. ${TWICE}`, "# Notices", "1. A notice is given in writing.", ""].join("\n"),
  );
  expect((await ao("save", file, "--close")).exit).toBe(0);
  expect((await ao("open", file, ...(track ? ["--track"] : []))).exit).toBe(0);
  return { file, body };
}

/** body.md with the line that holds the twice-found words rewritten by `to`. */
function edited(body: string, to: (line: string) => string[]): void {
  const lines = readFileSync(body, "utf8").split("\n");
  const k = lines.findIndex((l) => l.includes(TWICE));
  expect(k).toBeGreaterThanOrEqual(0);
  lines.splice(k, 1, ...to(lines[k] ?? ""));
  writeFileSync(body, lines.join("\n"));
}

it("offers a quote that is found once, and that quote saves", async () => {
  const { file, body } = await rules("Mooring rules.docx", false);
  edited(body, (l) => [l, NOTE]);
  const refused = await ao("save", file);
  expect(refused.text).toMatch(/quote more of the words around the one you mean, as comment on "charge a late fee, and"\.$/mu);
  expect(refused.text).not.toMatch(/write instead:/u);
  writeFileSync(body, readFileSync(body, "utf8").replace('on "charge a late fee":', 'on "charge a late fee, and":'));
  const saved = await ao("save", file);
  expect(saved.exit).toBe(0);
  expect(saved.text).toMatch(/: comment on "charge a late fee, and": Is the second charge meant\?$/mu);
});

it("offers no other paragraph's line for a comment line that replaces its paragraph in a tracked save", async () => {
  const { file, body } = await rules("Mooring rules two.docx", true);
  edited(body, () => [NOTE]);
  const refused = await ao("save", file);
  expect(refused.text).toMatch(/"charge a late fee" is in this line 2 times/u);
  expect(refused.text).not.toMatch(/write instead:/u);
  expect(refused.text).not.toMatch(/# Notices/u);
});
