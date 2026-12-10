// A short note under a table that a page break parts from it: ao look names the table that ends the page and the note
// that opens the next, with the move that keeps them on one page, where the note is the one line before the next
// heading or the end and the table is all on the page it ends.
import { mkdirSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { wordPages } from "./page-lines.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A folder of one body file holding these lines. */
function folderOf(lines: readonly string[]): string {
  const folder = join(dirname(written("seed.txt", new Uint8Array())), "Rota.docx.ao");
  mkdirSync(folder, { recursive: true });
  writeFileSync(join(folder, "body.md"), lines.join("\n"));
  return folder;
}

const NOTE = "Swap a shift by Friday noon.";
const lines = (note: string, after: readonly string[]): string[] => [
  "{hhhhh1} # Desk rota",
  "{ttttt1} ⟦table · 3 rows × 2 columns · header row · Table Grid⟧",
  "{rrrrr1} | Desk | Who |",
  "{rrrrr2} | Front | Ysolde |",
  "{rrrrr3} | Back | Bramwell |",
  `{nnnnn1} ${note}`,
  ...after,
];
const KEYS = ["{hhhhh2} # Keys", "{ppppp1} The keys hang in the back office."];
const pages = (note: string): string[][] => [
  ["Desk rota", "Desk Who", "Front Ysolde", "Back Bramwell"],
  [note, "Keys", "The keys hang in the back office."],
];

describe("a note a page break parts from its table", () => {
  it("is named with its table and the move that keeps them together, before a heading or at the end", () => {
    for (const after of [KEYS, []]) {
      const said = wordPages(pages(NOTE), [1, 2], folderOf(lines(NOTE, after))).breaks;
      expect(said).toHaveLength(1);
      expect(said[0]).toMatch(/^page 1: the table \{ttttt1\} .*\{nnnnn1\}.* page 2/u);
      expect(said[0]).toContain("[cells keep with next]");
    }
  });

  it("is not named when more text follows it before the next heading, or when it runs long", () => {
    const more = ["{ppppp2} Ask the desk lead for the spare key.", ...KEYS];
    expect(wordPages(pages(NOTE), [1, 2], folderOf(lines(NOTE, more))).breaks).toEqual([]);
    const long = Array.from(
      { length: 8 },
      () => "Swap a shift with a friend and tell the desk.",
    ).join(" ");
    expect(wordPages(pages(long), [1, 2], folderOf(lines(long, KEYS))).breaks).toEqual([]);
  });

  it("is not named when the table starts on an earlier page", () => {
    const three = [
      ["Desk rota", "Desk Who"],
      ["Front Ysolde", "Back Bramwell"],
      [NOTE, "Keys", "The keys hang in the back office."],
    ];
    const said = wordPages(three, [1, 2, 3], folderOf(lines(NOTE, KEYS))).breaks;
    expect(said.some((s) => s.includes("{nnnnn1}"))).toBe(false);
  });
});
