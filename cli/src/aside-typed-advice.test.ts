// A save that types the words of a change set aside in a comment, as the agent's own, says how to make it the
// reviewer's change instead without losing the rest of that save: put those words back as they were in a save, then
// turn the comment's ↳ line into "pending" in a save of its own. Followed, the reviewer's change is pending under
// their name and date, and every other edit of that save is still in the file.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { del, ins, lineOf, marks, p, r, turn } from "./testing/pond.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const TEGEN = 'w:author="Tegen Pascoe" w:date="2026-09-30T08:00:00Z"';
const BRIDGE = "The bridge opens at six each morning.";

const swap = (file: string, from: string, to: string): void =>
  editBody(file, (ls) => ls.map((l) => (/^\s*↳/u.test(l) ? l : l.replace(from, to))));

async function saved(file: string, flags: readonly string[] = []): Promise<string> {
  const s = await runAo(["save", file, ...flags], {});
  expect(s.exit, s.text).toBe(0);
  return s.text;
}

/** A file of `first` and the bridge's line, Tegen's pending change in `first` set aside in a comment. */
async function setAside(name: string, first: string, flags: readonly string[]): Promise<string> {
  const file = wordFile(name, [first, p(r(BRIDGE))].join(""));
  expect((await runAo(["open", file, ...flags], {})).exit).toBe(0);
  turn(file, (l) => /↳ pending (deletion|insertion) by Tegen Pascoe,/u.test(l), "pending", "comment");
  await saved(file, flags);
  return file;
}

/** The line the comment is on in the folder as a save laid it out. */
const lineNow = (file: string): number =>
  bodyLines(file).findIndex((l) => l.includes("Tegen Pascoe suggested")) + 1;

const advice = (said: string, at: number, back: string): string =>
  `${said} by this save, is what comment #1 (body.md line ${at}) says Tegen Pascoe suggested; this save wrote it as yours. To make it Tegen Pascoe's change instead, under their name and date, and keep the rest of this save: ${back} and save, then turn that ↳ line's "comment" into "pending" and save.`;

describe("a save that types a set-aside change's words beside other edits", () => {
  for (const flags of [[], ["--track"]])
    it(`advises edits that keep the rest of the save, and followed, they do${flags.length > 0 ? " (tracked)" : ""}`, async () => {
      const toll = p(r("The toll is "), del(11, TEGEN, "40"), ins(12, TEGEN, "45"), r(" pence a cart."));
      const file = await setAside("tolls.docx", toll, flags);
      swap(file, "toll is 40 pence", "toll is 45 pence");
      swap(file, "at six each", "at seven each");
      const typed = await saved(file, flags);
      expect(typed).toContain(advice('"45", typed', lineNow(file), 'write "40" again where this save typed "45"'));
      swap(file, "toll is 45 pence", "toll is 40 pence");
      await saved(file, flags);
      turn(file, (l) => l.includes("Tegen Pascoe suggested"), "comment", "pending");
      await saved(file, flags);
      expect(marks(mainXml(file)).filter((m) => m.includes("Tegen Pascoe"))).toEqual([
        'del Tegen Pascoe 2026-09-30T08:00:00Z "40"',
        'ins Tegen Pascoe 2026-09-30T08:00:00Z "45"',
      ]);
      expect(lineOf(file, "The bridge")).toMatch(/The bridge opens at seven each morning\.$/u);
    });

  it("for words of a deletion alone taken out, advises putting them back", async () => {
    const gate = p(r("The keeper shuts the"), del(21, TEGEN, " lower"), r(" gate at dusk."));
    const file = await setAside("gates.docx", gate, []);
    swap(file, "the lower gate", "the gate");
    swap(file, "at six each", "at seven each");
    const typed = await saved(file);
    expect(typed).toContain(advice('" lower", taken out', lineNow(file), 'put " lower" back where this save took it out'));
    swap(file, "the gate", "the lower gate");
    await saved(file);
    turn(file, (l) => l.includes("Tegen Pascoe suggested"), "comment", "pending");
    await saved(file);
    expect(marks(mainXml(file))).toEqual(['del Tegen Pascoe 2026-09-30T08:00:00Z " lower"']);
    expect(lineOf(file, "The bridge")).toMatch(/The bridge opens at seven each morning\.$/u);
  });
});
