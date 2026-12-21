// A title's ⚑ offers a line break only where each of the two lines it makes fits the title's box, and a title written
// with a line break whose part still wraps, drawn on three ragged lines, is named with a ⚑ at the save, not called clean.
import { readFileSync, rmSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** Too long for two lines of a title slide's title, and ending on a word alone when it wraps. */
const TITLE = "From rope works to riverside: how the town kept its kite field";

/** A new deck whose cover title is `words`, saved; the save's text. */
async function cover(file: string, words: string): Promise<string> {
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  edit(file, 1, /^\{[a-z0-9]+\} title · /u, (l) => `${l.replace(/:.*$/u, "")}: ${words}`);
  const s = await ao("save", file);
  expect(s.exit).toBe(0);
  return s.text;
}

/** The ⚑ lines under the cover's title. */
const titleFlags = (file: string): string[] => {
  const lines = readFileSync(slidePath(file, 1), "utf8").split("\n");
  const k = lines.findIndex((l) => /^\{[a-z0-9]+\} title · /u.test(l));
  const under: string[] = [];
  for (const l of lines.slice(k + 1)) {
    if (!l.startsWith("  ")) break;
    under.push(l);
  }
  return under.filter((l) => l.trim().startsWith("⚑ title"));
};

it("offers no line break for a title whose two lines would not each fit its box", async () => {
  const file = written("Rope works.pptx", new Uint8Array());
  await cover(file, TITLE);
  const flags = titleFlags(file);
  expect(flags).toHaveLength(1);
  expect(flags[0]).toMatch(/⚑ title's last line is one word, "field": ⍽ \(a no-break space\)/u);
  expect(flags[0]).not.toMatch(/↵/u);
});

it("names a title whose line break leaves a part that wraps, at the save that writes it", async () => {
  const file = written("Rope works broken.pptx", new Uint8Array());
  const text = await cover(file, "From rope works↵to riverside: how the town kept its kite field");
  const flag = `⚑ title's line break leaves "to riverside: how the town kept its kite field" wrapping, so it is drawn on 3 lines`;
  expect(titleFlags(file).map((l) => l.trim().slice(0, flag.length))).toEqual([flag]);
  expect(text).toContain(flag);
  expect(text).not.toMatch(/^No fault new since ao open is left in the file\.$/mu);
});
