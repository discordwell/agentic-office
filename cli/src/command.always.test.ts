// One round of the commands on a file of each kind: open, save, undo and close, with the code each
// ends with, and what a save wrote read by an ao that has seen none of it.
import { existsSync } from "node:fs";
import { afterEach, expect, test } from "vitest";
import { removeCopies, written } from "./testing/files.ts";
import { ao, bytesAt, EACH_KIND, folderOf, folderText, KINDS, LET, put, typed } from "./testing/kinds.ts";

afterEach(removeCopies);

/** The folder that an ao that never saw the file lays out of it. */
async function anew(path: string): Promise<string> {
  const copy = written(path.split("/").at(-1) ?? "", bytesAt(path));
  await ao("open", copy);
  return folderText(copy);
}

test.each(EACH_KIND)("%s is opened, saved, taken back and closed, and holds what was typed as long as the save stands", async (kind) => {
  const path = put(kind);
  const was = KINDS[kind].bytes;
  const open = await ao("open", path);
  expect([open.exit, open.text]).toEqual([0, expect.stringContaining(KINDS[kind].name)]);
  expect((await ao("save", path)).text).toMatch(/^Nothing to save/u);
  typed(path, LET, "Dunmarrow Sailing 12");
  // A folder with something typed in it that no save took is not closed.
  const early = await ao("close", path);
  expect([early.exit, existsSync(folderOf(path)), bytesAt(path)]).toEqual([1, true, was]);
  const save = await ao("save", path);
  expect([save.exit, save.text.split("\n")[0]]).toEqual([0, expect.stringMatching(new RegExp(`^Saved ${KINDS[kind].name}: `, "u"))]);
  const fresh = await anew(path);
  expect([fresh.includes("Dunmarrow Sailing 12"), fresh.includes("Skelby")]).toEqual([true, false]);
  expect((await ao("undo", path)).exit).toBe(0);
  expect([bytesAt(path), folderText(path).includes(LET)]).toEqual([was, true]);
  expect([(await ao("close", path)).exit, existsSync(folderOf(path))]).toEqual([0, false]);
});
