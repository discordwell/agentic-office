// A change set aside in a comment is taken later in one edit, which its ↳ line names: its "comment" turned into
// "pending". A save that types the words such a change holds, as the agent's own, says that edit too and the line it
// is on, so that the change can be the reviewer's, under their name and date, rather than the agent's.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { between, caspian, marks, pondRules, turn, wenna } from "./testing/pond.ts";

afterEach(removeCopies);

const hers = (l: string): boolean =>
  /↳ pending (deletion|insertion) by Wenna Polglaze, [^:]*: "4,000"$/u.test(l);

describe("a set-aside change taken later", () => {
  it("names on its ↳ line the one edit that makes it the reviewer's change", async () => {
    const file = pondRules("Pond rules.docx");
    expect((await runAo(["bring", file, wenna(), caspian()], {})).exit).toBe(0);
    expect(bodyLines(file)).toContainEqual(
      expect.stringMatching(
        /^ {2}↳ comment #1 by Agent on "about 4,500".*: Caspian Threlfall suggested: replace "about 4,000" with "nearly 5,000"\. This clashes with Wenna Polglaze's change of the same words\.$/u,
      ),
    );
    turn(file, (l) => l.includes("Caspian Threlfall suggested"), "comment", "pending");
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(marks(between(file, "The pond holds", "litres of water"))).toEqual([
      'del Caspian Threlfall 2026-12-02T10:30:00Z "about 4,000"',
      'ins Caspian Threlfall 2026-12-02T10:30:00Z "nearly 5,000"',
    ]);
  });

  it("is named, with that edit and its line, by a save that types its words as the agent's", async () => {
    const file = pondRules("Pond rules.docx");
    expect((await runAo(["bring", file, wenna()], {})).exit).toBe(0);
    turn(file, hers, "pending", "comment");
    expect((await runAo(["save", file], {})).exit).toBe(0);
    editBody(file, (ls) => ls.map((l) => l.replace("about 4,000 litres", "about 4,500 litres")));
    const typed = await runAo(["save", file, "--track"], {});
    expect(typed.exit, typed.text).toBe(0);
    const at = bodyLines(file).findIndex((l) => l.includes("Wenna Polglaze suggested")) + 1;
    expect(at).toBeGreaterThan(0);
    expect(typed.text).toContain(
      `"4,500", typed by this save, is what comment #1 (body.md line ${at}) says Wenna Polglaze suggested; this save wrote it as yours. To make it Wenna Polglaze's change instead, under their name and date, and keep the rest of this save: write "4,000" again where this save typed "4,500" and save, then turn that ↳ line's "comment" into "pending" and save.`,
    );
  });

  it("is not named by a save that types other words on its line", async () => {
    const file = pondRules("Pond rules.docx");
    expect((await runAo(["bring", file, wenna()], {})).exit).toBe(0);
    turn(file, hers, "pending", "comment");
    expect((await runAo(["save", file], {})).exit).toBe(0);
    editBody(file, (ls) => ls.map((l) => l.replace("litres of water", "litres of rain water")));
    const typed = await runAo(["save", file, "--track"], {});
    expect(typed.exit, typed.text).toBe(0);
    expect(typed.text).not.toContain("typed by this save, is what comment");
  });
});
