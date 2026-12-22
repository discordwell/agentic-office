// The side of a clash ao bring left in a comment, chosen later in one edit: turning that comment's ↳ line's "comment"
// into "pending" or "accept" and saving makes it the reviewer's change, under the reviewer's own name and date (or
// written directly), rejects the other reviewer's change on those words, and takes the comment away; ao undo takes it
// back. Turned beside other edits, the line is held and the others are written.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import {
  between,
  caspian,
  comments,
  lineOf,
  marks,
  pondRules,
  turn,
  undated,
  wenna,
} from "./testing/pond.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const CASPIANS = 'Agent: Caspian Threlfall suggested: replace "about 4,000" with "nearly 5,000". This clashes with Wenna Polglaze\'s change of the same words.';
const his = (l: string): boolean => /↳ comment #\d+ by Agent .*: Caspian Threlfall suggested: /u.test(l);

describe("the left-out side of a clash chosen later, in one edit", () => {
  for (const mode of ["pending", "accept"] as const)
    it(`makes Caspian's comment his change, ${mode}, under his name and date`, async () => {
      const file = pondRules("Pond rules.docx");
      const brought = await runAo(["bring", file, wenna(), caspian()], {});
      expect(brought.exit, brought.text).toBe(0);
      expect(brought.text).toContain(
        'as a word holds one deletion: to make it their change instead, turn that ↳ comment line\'s "comment" into "pending" (or "accept") and save.',
      );
      expect(undated(file)).toEqual([CASPIANS]);
      turn(file, his, "comment", mode);
      const saved = await runAo(["save", file], {});
      expect(saved.exit, saved.text).toBe(0);
      expect(saved.text).toContain(
        'Rejected, as it changes the same words: Wenna Polglaze\'s pending deletion "4,000"; Wenna Polglaze\'s pending insertion "4,500".',
      );
      expect(marks(between(file, "The pond holds", "litres of water"))).toEqual(
        mode === "pending"
          ? [
              'del Caspian Threlfall 2026-12-02T10:30:00Z "about 4,000"',
              'ins Caspian Threlfall 2026-12-02T10:30:00Z "nearly 5,000"',
            ]
          : [],
      );
      expect(comments(file)).toEqual([]);
      if (mode === "accept")
        expect(lineOf(file, "The pond holds")).toMatch(
          /The pond holds nearly 5,000 litres of water\.$/u,
        );
      // Wenna's change elsewhere stays pending.
      expect(marks(mainXml(file))).toContain('del Wenna Polglaze 2026-12-01T09:00:00Z " only"');
      const undone = await runAo(["undo", file], {});
      expect(undone.exit, undone.text).toBe(0);
      expect(undated(file)).toEqual([CASPIANS]);
    });

  it("holds the turned line when the save makes other edits too, writes those, and takes it on the next save", async () => {
    const file = pondRules("Pond rules.docx");
    expect((await runAo(["bring", file, wenna(), caspian()], {})).exit).toBe(0);
    turn(file, his, "comment", "pending");
    editBody(file, (ls) =>
      ls.map((l) => l.replace("on the last Saturday", "on the first Saturday")),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.text).toContain("A comment made into its change is saved on its own");
    expect(lineOf(file, "Volunteers meet")).toMatch(/on the first Saturday\.$/u);
    expect(undated(file)).toEqual([CASPIANS]);
    const next = await runAo(["save", file], {});
    expect(next.exit, next.text).toBe(0);
    expect(comments(file)).toEqual([]);
    expect(marks(between(file, "The pond holds", "litres of water"))).toEqual([
      'del Caspian Threlfall 2026-12-02T10:30:00Z "about 4,000"',
      'ins Caspian Threlfall 2026-12-02T10:30:00Z "nearly 5,000"',
    ]);
  });
});
