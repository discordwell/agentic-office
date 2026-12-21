// A tracked save whose every change is one Word has no tracked form for, as a section's page numbers starting again, a
// style's look or a file's property, says on its first line that it was made directly, as its note does: the first
// line said it was tracked.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

/** A saved file of two sections. */
async function twoParts(): Promise<string> {
  const file = written("ferry.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  const break_ = "⟦section break · next page⟧";
  editBody(file, (ls) => [
    "The early crossing.",
    break_,
    "The late crossing.",
    ...ls.filter((l) => l.includes("⟦end of")),
  ]);
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return file;
}
const restart = (file: string): void =>
  editBody(file, (ls) =>
    ls.map((l) => l.replace(/\] ⟦end of/u, " · page numbers from 1] ⟦end of")),
  );
const styles = (file: string, from: RegExp, to: string): void => {
  const path = join(`${file}.ao`, "styles.md");
  const had = readFileSync(path, "utf8");
  expect(had).toMatch(from);
  writeFileSync(path, had.replace(from, to));
};
const DIRECTLY =
  'made directly as "Agent", as Word has no tracked form for such a change.';

it("says page numbers that start again were written directly, once", async () => {
  const file = await twoParts();
  restart(file);
  const out = await runAo(["save", file, "--track"], {});
  expect(out.exit, out.text).toBe(0);
  expect(mainXml(file)).toContain('<w:pgNumType w:start="1"/>');
  expect(mainXml(file)).not.toContain("Change ");
  expect(out.text.split("\n")[0]).toBe(`Saved ferry.docx: 1 change, ${DIRECTLY}`);
  expect(out.text).not.toContain("tracked as");
});

it("says the same of a style's look and a file's property", async () => {
  const file = await twoParts();
  styles(file, /^(no marker +Normal · )Calibri 11/mu, "$1Georgia 12");
  styles(file, /title ""/u, 'title "Crossings"');
  const out = await runAo(["save", file, "--track"], {});
  expect(out.exit, out.text).toBe(0);
  expect(out.text.split("\n")[0]).toBe(`Saved ferry.docx: 2 changes, ${DIRECTLY}`);
});

it("still says a save that tracks a change of its own is tracked", async () => {
  const file = await twoParts();
  restart(file);
  editBody(file, (ls) => ls.map((l) => l.replace("late crossing", "last crossing")));
  const out = await runAo(["save", file, "--track"], {});
  expect(out.exit, out.text).toBe(0);
  expect(out.text.split("\n")[0]).toBe('Saved ferry.docx: 2 changes, tracked as "Agent".');
});
