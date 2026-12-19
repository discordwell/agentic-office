// A ↳ line turned in a save that also edits the line it is under: a set-aside comment's "comment" into "pending", or
// another author's pending change's "pending" into "comment". The edit is saved and the turned line is held, as it is
// beside an edit of another line, and a save with no other edit then makes it. An edit of the very words the turned
// line's comment is on would leave that save nothing to make: that save is refused, naming the edit's line and words
// and the edit to leave for the next save, and done so, the next save makes the change.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { comments, del, ins, lineOf, marks, p, r, turn, undated } from "./testing/pond.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const LOWENNA = 'w:author="Lowenna Kitto" w:date="2026-08-21T15:10:00Z"';
const HERS = [
  'del Lowenna Kitto 2026-08-21T15:10:00Z "20"',
  'ins Lowenna Kitto 2026-08-21T15:10:00Z "25"',
];
const SET_ASIDE = 'Agent: Lowenna Kitto suggested: replace "20" with "25"';
const hers = (l: string): boolean => l.includes("pending deletion by Lowenna Kitto,");
const aside = (l: string): boolean => l.includes(": Lowenna Kitto suggested: ");

const swap = (file: string, from: string, to: string): void =>
  editBody(file, (ls) => ls.map((l) => (/^\s*↳/u.test(l) ? l : l.replace(from, to))));

/** The hall's file, Lowenna's replacement of "20" with "25" pending, laid out. */
async function hall(): Promise<string> {
  const file = wordFile(
    "hall.docx",
    [
      p(r("The hire of the hall is "), del(11, LOWENNA, "20"), ins(12, LOWENNA, "25"), r(" pounds an evening.")),
      p(r("The kitchen closes at ten.")),
      p(r("The porch shuts at eleven.")),
    ].join(""),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  return file;
}

/** The same, her replacement set aside in a comment by a save of its own. */
async function setAside(): Promise<string> {
  const file = await hall();
  turn(file, hers, "pending", "comment");
  const s = await runAo(["save", file], {});
  expect(s.exit, s.text).toBe(0);
  expect(undated(file)).toEqual([SET_ASIDE]);
  return file;
}

describe("a turned ↳ line in a save that edits its own line", () => {
  it("comment into pending: the edit saved, the line held, and the next save makes the change", async () => {
    const file = await setAside();
    turn(file, aside, "comment", "pending");
    swap(file, "pounds an evening", "pounds a night");
    const held = await runAo(["save", file], {});
    expect(held.text).toMatch(/^Saved hall\.docx: 1 change/u);
    expect(held.text).toContain(
      "A comment made into its change is saved on its own: this line stays as you turned it, and a save with no other edit makes the change.",
    );
    expect(lineOf(file, "The hire")).toMatch(/The hire of the hall is 20 pounds a night\.$/u);
    expect(bodyLines(file).filter((l) => l.includes("↳ pending #1 by Agent"))).toHaveLength(1);
    const next = await runAo(["save", file], {});
    expect(next.exit, next.text).toBe(0);
    expect(marks(mainXml(file))).toEqual(HERS);
    expect(comments(file)).toEqual([]);
    expect(lineOf(file, "The hire")).toMatch(/The hire of the hall is 25 pounds a night\.$/u);
  });

  it("pending into comment: the edit saved, the line held, and the next save sets the change aside", async () => {
    const file = await hall();
    turn(file, hers, "pending", "comment");
    swap(file, "pounds an evening", "pounds a night");
    const held = await runAo(["save", file], {});
    expect(held.text).toMatch(/^Saved hall\.docx: 1 change/u);
    expect(held.text).toContain(
      "A pending change set aside in a comment is saved on its own: this line stays as you turned it, and a save with no other edit makes the comment.",
    );
    expect(lineOf(file, "The hire")).toMatch(/The hire of the hall is 25 pounds a night\.$/u);
    const next = await runAo(["save", file], {});
    expect(next.exit, next.text).toBe(0);
    expect(undated(file)).toEqual([SET_ASIDE]);
    expect(marks(mainXml(file))).toEqual([]);
    expect(lineOf(file, "The hire")).toMatch(/The hire of the hall is 20 pounds a night\.$/u);
  });

  it("beside a line the save refuses, the turned line is named once, as it still stands turned", async () => {
    const file = await setAside();
    const at = bodyLines(file).findIndex(aside) + 1;
    turn(file, aside, "comment", "pending");
    swap(file, "pounds an evening", "pounds a night");
    const note = '  ↳ comment on "larder": Check this.';
    editBody(file, (ls) => ls.flatMap((l) => (l.includes("The kitchen closes") ? [l, note] : [l])));
    const held = await runAo(["save", file], {});
    expect(held.exit).toBe(1);
    expect(held.text).toContain(
      `body.md line ${at}: A comment made into its change is saved on its own: this line stays as you turned it, and a save with no other edit makes the change.`,
    );
    expect(held.text).not.toContain("not kept as you turned it");
    expect(held.text.split("Not written, and left in your files as you wrote them:")).toHaveLength(2);
    expect(lineOf(file, "The hire")).toMatch(/The hire of the hall is 20 pounds a night\.$/u);
    expect(bodyLines(file).filter((l) => l.includes("↳ pending #1 by Agent"))).toHaveLength(1);
    editBody(file, (ls) => ls.filter((l) => l !== note));
    const next = await runAo(["save", file], {});
    expect(next.exit, next.text).toBe(0);
    expect(marks(mainXml(file))).toEqual(HERS);
    expect(comments(file)).toEqual([]);
  });

  it("is refused beside an edit of the words its comment is on, naming that edit and the one to leave", async () => {
    const file = await setAside();
    const at = bodyLines(file).findIndex(aside) + 1;
    turn(file, aside, "comment", "pending");
    swap(file, "hall is 20 pounds", "hall is 22 pounds");
    const refused = await runAo(["save", file], {});
    expect(refused.exit).toBe(1);
    expect(refused.text).toContain(
      `body.md line ${at}: comment #1 turned into "pending" makes the change it says of "20", which this save also edits in line ${at - 1} ("20" → "22"); made after that edit, it would find no "20". Leave the edit for the next save: write "20" for "22" in line ${at - 1} again and save to make this line's change. Or turn line ${at} back into "comment" to make the edit alone.`,
    );
    expect(undated(file)).toEqual([SET_ASIDE]);
    swap(file, "hall is 22 pounds", "hall is 20 pounds");
    const took = await runAo(["save", file], {});
    expect(took.exit, took.text).toBe(0);
    expect(marks(mainXml(file))).toEqual(HERS);
  });
});
