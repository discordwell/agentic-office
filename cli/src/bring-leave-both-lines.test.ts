// Both ↳ lines of another author's pending replacement, its deletion and its insertion, turned from "pending" into
// "comment" set the one replacement aside in one comment, as either line alone does, with the same receipt; beside
// another edit the lines are held, and a save of those lines alone then makes the comment. A turned line that cannot be
// made is refused with the line named.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { lineOf, marks, pondRules, turn, undated, wenna } from "./testing/pond.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const replacement = (l: string): boolean =>
  /↳ pending (deletion|insertion) by Wenna Polglaze, [^:]*: "(4,000|4,500)"$/u.test(l);
const deletion = (l: string): boolean =>
  /↳ pending deletion by Wenna Polglaze, [^:]*: "4,000"$/u.test(l);
const SAID = 'Agent: Wenna Polglaze suggested: replace "4,000" with "4,500"';

/** The receipt's lines before the folder's guide, which names the file's own folder. */
const receipt = (text: string): string => text.slice(0, text.indexOf("\n\n"));

describe("both lines of a pending replacement turned into a comment", () => {
  it("set it aside in one comment, with the receipt either line alone gets", async () => {
    const one = pondRules("Pond rules.docx");
    expect((await runAo(["bring", one, wenna()], {})).exit).toBe(0);
    turn(one, deletion, "pending", "comment");
    const alone = await runAo(["save", one], {});
    expect(alone.exit, alone.text).toBe(0);
    const both = pondRules("Pond rules.docx");
    expect((await runAo(["bring", both, wenna()], {})).exit).toBe(0);
    turn(both, replacement, "pending", "comment");
    const saved = await runAo(["save", both], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text).not.toContain("is in the file");
    expect(receipt(saved.text)).toBe(receipt(alone.text));
    expect(undated(both)).toEqual([SAID]);
    expect(marks(mainXml(both))).toEqual([
      'ins Wenna Polglaze 2026-12-01T09:00:00Z "wedding "',
      'del Wenna Polglaze 2026-12-01T09:00:00Z " only"',
    ]);
    expect(lineOf(both, "The pond holds")).toMatch(/The pond holds about 4,000 litres of water\.$/u);
  });

  it("beside another edit are held, and a save of them alone then makes the comment", async () => {
    const file = pondRules("Pond rules.docx");
    expect((await runAo(["bring", file, wenna()], {})).exit).toBe(0);
    turn(file, replacement, "pending", "comment");
    editBody(file, (ls) =>
      ls.map((l) => l.replace("on the last Saturday", "on the first Saturday")),
    );
    const held = await runAo(["save", file], {});
    expect(held.text).toContain("A pending change set aside in a comment is saved on its own");
    expect(lineOf(file, "Volunteers meet")).toMatch(/on the first Saturday\.$/u);
    const next = await runAo(["save", file], {});
    expect(next.exit, next.text).toBe(0);
    expect(undated(file)).toEqual([SAID]);
  });
});

describe("a turned ↳ line whose change or comment cannot be made", () => {
  it("is refused, naming the line", async () => {
    const file = pondRules("Pond rules.docx");
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (ls) =>
      ls.flatMap((l) =>
        l.endsWith("The sluice is opened only by the warden.")
          ? [l, '  ↳ comment on "warden": Which warden?']
          : [l],
      ),
    );
    expect((await runAo(["save", file], {})).exit).toBe(0);
    const at = bodyLines(file).findIndex((l) => l.includes("Which warden?")) + 1;
    turn(file, (l) => l.includes("Which warden?"), "comment", "pending");
    const refused = await runAo(["save", file], {});
    expect(refused.exit).toBe(1);
    expect(refused.text).toMatch(
      new RegExp(`^Not saved: body\\.md line ${at}: the comment "Which warden\\?" does not say a change`, "u"),
    );
  });
});
