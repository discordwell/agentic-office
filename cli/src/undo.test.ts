// ao undo: each save of a file is taken back, one a call, with its folder open, after a close and in a folder laid out
// again, and what somebody typed or another program wrote since is never lost by it.
import { existsSync, writeFileSync } from "node:fs";
import { afterEach, expect, test, vi } from "vitest";
import { word } from "../../calls/src/testing/word.ts";
import { p, written as typedAs } from "../../calls/src/testing/word-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { ao, bytesAt, folderOf, folderText, KINDS, LET, onEachKind, put, typed } from "./testing/kinds.ts";
import { linesOn, savedOn } from "./testing/word-saved.ts";

afterEach(() => {
  vi.useRealTimers();
  vi.unstubAllEnvs();
  removeCopies();
});

/** The words of a file typed for others in its folder, which is laid out where there is none, and saved. */
async function saved(path: string, was: string, now: string, ...flags: string[]): Promise<{ readonly text: string; readonly bytes: Uint8Array }> {
  if (!existsSync(folderOf(path))) await ao("open", path);
  typed(path, was, now);
  const r = await ao("save", path, ...flags);
  if (r.exit !== 0) throw new Error(r.text);
  return { text: r.text, bytes: bytesAt(path) };
}

test("saves are taken back one a call, before a close, after it and in a folder laid out again", () => onEachKind(async (kind) => {
  const path = put(kind);
  const was = KINDS[kind].bytes;
  const first = await saved(path, "Skelby", "Dunmarrow");
  const second = await saved(path, "Sailing 12", "Sailing 14", "--close");
  expect(second.text).toContain("ao undo");
  const one = await ao("undo", path);
  expect([one.exit, bytesAt(path), existsSync(folderOf(path))]).toEqual([0, first.bytes, false]);
  await ao("open", path);
  expect([(await ao("undo", path)).exit, bytesAt(path), folderText(path).includes(LET)]).toEqual([0, was, true]);
  expect((await ao("undo", path)).text).toContain("Nothing to undo");
  // Of saves that each closed the folder the last goes first too.
  if (kind !== "a Word file") return;
  await ao("close", path);
  await saved(path, "Skelby", "Dunmarrow", "--close");
  await saved(path, "Sailing 12", "Sailing 14", "--close");
  await ao("undo", path);
  await ao("undo", path);
  expect(bytesAt(path)).toEqual(was);
}));

test("an undo leaves a file that another program wrote since, and says at once where nothing is kept: no save, a day later, or no place to keep it", async () => {
  const path = put("a Word file");
  expect((await ao("undo", path)).text).toContain("Nothing to undo: no save of Slips.docx is kept.");
  await saved(path, "Skelby", "Dunmarrow", "--close");
  const theirs = word(p("No slips are left."));
  writeFileSync(path, theirs);
  const undo = await ao("undo", path);
  expect([undo.exit, undo.text, bytesAt(path)]).toEqual([1, expect.stringContaining("Not undone: Slips.docx changed on disk since"), theirs]);
  const now = await saved(path, "No slips", "Two slips", "--close");
  vi.useFakeTimers({ toFake: ["Date"], now: Date.now() + 25 * 60 * 60_000 });
  expect([(await ao("undo", path)).text, bytesAt(path)]).toEqual([expect.stringContaining("Nothing to undo"), now.bytes]);
  vi.useRealTimers();
  await saved(path, "Two slips", "Three slips");
  for (const key of ["AO_DATA", "CLAUDE_PLUGIN_DATA", "XDG_CACHE_HOME", "HOME", "TMPDIR"]) vi.stubEnv(key, "/dev/null/none");
  const close = await ao("close", path);
  expect([close.exit, close.text]).toEqual([0, expect.stringContaining("ao undo cannot take back a save of Slips.docx from now on")]);
});

test("an undo is held while the folder has something that no save took, and says what would be lost; the line that the undone save refused stays as typed", async () => {
  const path = put("a Word file");
  await saved(path, "Skelby", "Dunmarrow");
  const refused = await savedOn(path, typedAs(["by the month", "by the ⟦month"]));
  expect([refused.exit, refused.said]).toEqual([1, expect.stringMatching(/^Not saved: [\s\S]*ao open "Slips\.docx" --fresh/u)]);
  const held = await ao("undo", path);
  expect([held.exit, held.text]).toEqual([1, expect.stringMatching(/^Not undone: [\s\S]*ao open "Slips\.docx" --fresh/u)]);
  expect([linesOn(path)[1], linesOn(path)[0]]).toEqual(["Slips are let by the ⟦month.", "Dunmarrow Sailing 12"]);
  // --fresh drops the line that was refused and nothing that was saved.
  await ao("open", path, "--fresh");
  expect(linesOn(path)).toEqual(["Dunmarrow Sailing 12", "Slips are let by the month."]);
  // A save that wrote one line and refused another is taken back, and the refused one is still as it was typed.
  const part = await savedOn(path, typedAs(["Dunmarrow", "Heron"], ["by the month", "by the ⟦month"]));
  expect([part.exit, part.said]).toEqual([1, expect.stringContaining("ao undo")]);
  expect((await ao("undo", path)).exit).toBe(0);
  expect(linesOn(path)).toEqual(["Dunmarrow Sailing 12", "Slips are let by the ⟦month."]);
});
