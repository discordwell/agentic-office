// What a save tells several lines that asked for a printed highlight or underline holds when the next save writes all of
// it at once: notes that share one margin are given room together, a printed note the same save refused among them. A
// line whose words are not on its page, or stand on it twice, is told that first.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { addNotes, letterPage, printedNotes } from "./testing/pdf-written.ts";

afterEach(removeCopies);

/** Running text to half an inch from each edge: its margins hold a printed note or two, not one for each line. */
const lease = (): Uint8Array =>
  letterPage(
    [
      "1. The renter shall pay a rent of nine hundred coins each month, on the first day of the month, and the rent",
      "for any part month is set by the days in it. The owner may raise the rent once a year by no more than four",
      "percent on thirty days of notice to the renter. 2. The renter shall keep the rooms clean and dry, and shall",
      "report any leak within two days after it is found. 3. The owner keeps a spare key at the front desk, and the",
      "renter shall hand back every key on the last day of the stay, or pay for a new lock and for its fitting.",
    ].map((t, i) => `0 g BT /F1 10 Tf 40 ${700 - 14 * i} Td (${t}) Tj ET`),
  );

const SAY: Readonly<Record<string, string>> = {
  "nine hundred coins": "Agreed on the call: eight hundred, from the next month on.",
  "part month": "Ask the owner to confirm this in writing before the end of the week.",
  "thirty days": "This was sixty in the last draft; say which of the two holds, and why.",
  "two days": "Take this out.",
  "spare key": "Who pays when it is lost?",
  "new lock": "See the letter of the second of May, which says the same in other words.",
};

/** The lines the receipt's refusals offer, whole: a refused printed note's height is given its own text again. */
function offered(said: string): string[] {
  return said.split("\n").flatMap((l) => {
    if (!/^\s*notes\.md line \d+ \(/u.test(l)) return [];
    const text = Object.entries(SAY).find(([words]) => l.includes(words.slice(0, 9)))?.[1] ?? "";
    return [...l.slice(l.indexOf("`) ")).matchAll(/`((?:printed|highlight|underline) [^`]*: [^`]*)`/gu)].map((m) =>
      (m[1] ?? "").replace("...", text),
    );
  });
}

async function saved(file: string, lines: readonly string[]): Promise<string> {
  const notes = join(`${file}.ao`, "notes.md");
  const refused = /^(?:printed|highlight|underline) .*\n/gmu;
  writeFileSync(notes, readFileSync(notes, "utf8").replace(refused, ""));
  addNotes(file, lines);
  return (await runAo(["save", file], {})).text;
}

it.each([
  ["marks alone", () => "printed highlight"],
  ["marks and printed notes in turn", (i: number) => (i % 2 === 0 ? "printed" : "printed underline in red")],
])("tells lines that share one margin what the next save writes whole: %s", async (_, kind) => {
  const file = written("Lease.pdf", lease());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const asked = Object.entries(SAY).map(([words, text], i) => {
    const as = kind(i);
    return `${as} on page 1 ${as === "printed" ? "after " : ""}"${words}": ${text}`;
  });
  const first = await saved(file, asked);
  const lines = offered(first);
  // Each text is printed beside its words or at a height of the page, whatever its line was told.
  expect(lines.length).toBeGreaterThan(6);

  const next = await saved(file, lines);
  expect(next).not.toContain("Not written");
  expect(printedNotes(file)).toHaveLength(6);
});

it("says first that a printed mark's words are not on its page, or are on it twice", async () => {
  const file = written("Lease.pdf", lease());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const said = await saved(file, [
    'printed highlight in green on page 1 "thirty nights": Take this out.',
    'printed underline on page 1 "the rent": Who pays when it is lost?',
    'printed highlight on page 1 "spare key": Ask where it hangs.',
  ]);
  const [missing = "", twice = "", there = ""] = said
    .split("\n")
    .filter((l) => /^\s*notes\.md line/u.test(l))
    .map((l) => l.replace(/^.*?…: /u, ""));
  expect(missing).toMatch(/^"thirty nights" is not on page 1: copy the words from the page's file in pages\//u);
  expect(missing).toContain('`highlight in green on page 1 "...": Take this out.`');
  expect(missing).toContain('`printed in green on page 1 after "...": Take this out.`');
  expect(missing).not.toContain('"thirty nights": Take this out.`');
  expect(twice).toMatch(/^"the rent" is in \d places: add #2 after the quote for the second/u);
  expect(twice).toContain('`underline on page 1 "...": Who pays when it is lost?`');
  expect(there).toContain('`printed on page 1 after "spare key": Ask where it hangs.`');
});
