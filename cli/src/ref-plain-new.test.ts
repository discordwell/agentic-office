// A clause's number typed as plain words, "clause 5.1", among a line's new words, in a document whose own references are
// live: it is made one of them where it names one clause without doubt, and said; in every other case it stays words.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { line, pierRules, refsLead, refsShown } from "./testing/numbered-refs.ts";
import { run } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const token = (shown: string): string => `⟦field REF: "${shown}"⟧`;
const words = (l: string): string => l.replace(/^\{\w+\} /u, "").replace(/⟨[^⟩]*⟩ /u, "");
const indexOf = (lines: readonly string[], part: string): number => {
  const at = lines.findIndex((l) => l.includes(part));
  expect(at, part).toBeGreaterThanOrEqual(0);
  return at;
};
const under =
  (part: string, text: string) =>
  (lines: string[]): string[] => {
    const at = indexOf(lines, part);
    return lines.toSpliced(at + 1, 0, words(lines[at] ?? "").replace(/[A-Z].*$/u, () => text));
  };
const edited =
  (part: string, from: string, to: string) =>
  (lines: string[]): string[] => {
    const at = indexOf(lines, part);
    return lines.with(at, (lines[at] ?? "").replace(from, () => to));
  };
/** A clause "Dogs" before "Swimming", which moves every later number one up. */
const dogs = (lines: string[]): string[] => {
  const at = indexOf(lines, "Swimming");
  return lines.toSpliced(at, 0, words(lines[at] ?? "").replace("Swimming", "Dogs"));
};

async function save(
  file: string,
  track: readonly string[],
  ...edits: readonly ((lines: string[]) => string[])[]
): Promise<string> {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  for (const edit of edits) editBody(file, edit);
  const saved = await runAo(["save", file, ...track], {});
  expect(saved.exit, saved.text).toBe(0);
  return saved.text;
}
const reads = (file: string, end: string): boolean => bodyLines(file).some((l) => l.endsWith(end));
const OWN = ["3", "4", "4", "3.1(b)", "3"];

for (const track of [[], ["--track"]] as const) {
  const how = track.length === 0 ? "" : ", tracked";
  describe(`a clause's number typed plain in new words${how}`, () => {
    it("is live on a new line, each of several, and said", async () => {
      const file = pierRules();
      const text = await save(file, track, under("A boat is tied", "Rods are kept as clause 5 and clauses 4 and 3.1(b) say."));
      expect(reads(file, `kept as clause ${token("5")} and clauses ${token("4")} and ${token("3.1(b)")} say.`)).toBe(true);
      expect(refsLead(file).slice(2, 5)).toEqual(["_Ref105", "_Ref104", "_Ref131"]);
      expect(text).toContain('its "5" is a live reference to "5. Fees" now');
    });

    it("is live among a kept line's new words, and in a new table's cell, and said there too", async () => {
      const file = pierRules();
      const table = (lines: string[]): string[] => [...lines.slice(0, -1), "", "| Rule | Where |", "| Lamps | See clause 4 |", "", ...lines.slice(-1)];
      const text = await save(file, track, edited("A boat is tied", "both ends", "both ends, as clause 5 asks"), table);
      expect(reads(file, `both ends, as clause ${token("5")} asks.`)).toBe(true);
      expect(reads(file, `| Lamps | See clause ${token("4")} |`)).toBe(true);
      expect(text).toContain('its "4" is a live reference to "4. Lights" now');
    });

    it("stays words where another document may be meant, or the line's own label", async () => {
      const file = pierRules();
      const added = [
        "Read clause 4 of the old lease, clause 5 of the Slipways Act and the Lease, clause 3.",
        "Read section 4, clause 44 and clause 5% first.",
        "Clause 5: Fees again",
      ];
      await save(file, track, ...added.map((t) => under("A boat is tied", t)));
      expect(refsShown(file)).toEqual(OWN);
      for (const t of added) expect(reads(file, t)).toBe(true);
    });

    it("stays words where only the number of an old phrase was changed", async () => {
      const file = pierRules(line(run("Lamps are as clause 4 says.")));
      await save(file, track, edited("Lamps are", "clause 4", "clause 5"));
      expect(refsShown(file)).toEqual(OWN);
      expect(reads(file, "Lamps are as clause 5 says.")).toBe(true);
    });

    it("stays words where the save gives the number to another clause, and is live where it does not", async () => {
      const file = pierRules();
      await save(file, track, under("A boat is tied", "Rods are kept as clause 4 and clause 1.1 say."), dogs);
      expect(reads(file, `Rods are kept as clause 4 and clause ${token("1.1")} say.`)).toBe(true);
    });

    it("says once which two clauses a number left as words may mean, and what makes it live", async () => {
      const file = pierRules();
      const lines = ["Rods are kept as clause 4 says.", "Nets are dried as clause 4 says."];
      const text = await save(file, track, ...lines.map((t) => under("A boat is tied", t)), dogs);
      const said = text.split("\n").filter((l) => l.includes("stays plain words"));
      expect(said).toHaveLength(1);
      const [nets, rods] = lines.toReversed().map((t) => bodyLines(file).findIndex((l) => l.endsWith(t)) + 1);
      // A tracked save has the ↳ line of each between them.
      const at = track.length === 0 ? `${nets}-${rods}` : `${nets}, ${rods}`;
      expect(said[0]).toContain(`"4" on body.md lines ${at} was "Lights" before this save, which is 5 now, and it is "Fishing" now`);
      expect(said[0]).toContain(`write ${token("5")} for the first, or ${token("4")} for the second`);
      await save(file, track, edited("Nets are", "clause 4", `clause ${token("5")}`), edited("Rods are", "clause 4", `clause ${token("4")}`));
      const led = refsLead(file);
      expect(led).toContain("_Ref104");
      expect(refsShown(file).slice(2, 4)).toEqual(["5", "4"]);
      expect(led.slice(2, 4)).toEqual(["_Ref104", "_Ref103"]);
    });

    it("says so of a table's cell, with a sub item's whole number", async () => {
      const file = pierRules();
      const table = (lines: string[]): string[] => [...lines.slice(0, -1), "", "| Rule | Where |", "| Rods | See clause 3.1(b) |", "", ...lines.slice(-1)];
      const text = await save(file, track, table, dogs);
      const row = bodyLines(file).findIndex((l) => l.endsWith("| Rods | See clause 3.1(b) |")) + 1;
      expect(row).toBeGreaterThan(0);
      expect(text).toContain(`"3.1(b)" on body.md line ${row} was "after six." before this save, which is 4.1(b) now, and no clause has it now (write ${token("4.1(b)")} to lead there)`);
    });

    it("says so where the save took the number's clause out", async () => {
      const file = pierRules();
      const out = (lines: string[]): string[] => lines.toSpliced(indexOf(lines, "Fees"), 2);
      const text = await save(file, track, under("A boat is tied", "Rods are kept as clause 5 says."), out);
      expect(reads(file, "Rods are kept as clause 5 says.")).toBe(true);
      expect(text).toMatch(/"5" on body\.md line \d+ was a clause this save took out \(body\.md, was line \d+\), and no clause has it now/u);
    });

    it("stays words in a document whose own references are plain", async () => {
      const own = ["1. Boats", "2. Swimming, see clause 1.", "3. Fees, see clause 2."];
      const file = wordFile("Plain rules.docx", own.map((t) => line(run(t))).join(""));
      await save(file, track, under("Fees, see", "Rods are kept as clause 2 says."));
      expect(refsShown(file)).toEqual([]);
      expect(reads(file, "Rods are kept as clause 2 says.")).toBe(true);
    });
  });
}
