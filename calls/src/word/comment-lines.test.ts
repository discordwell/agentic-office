// Comments as ↳ lines of the folder: new ones, answers, settled and opened again and taken out; the words they name; and
// what becomes of one whose words a save strikes, moves, decides or takes out.
import { describe, expect, it, test } from "vitest";
import { each } from "../testing/each.ts";
import { linesOf } from "../testing/calls.ts";
import { turned, words } from "../testing/word-marks.ts";
import { file, laidOut, p, saved, under, type SaveAs, type WordSaved } from "../testing/word-folder.ts";
import { commented, para, partOf, run, table, tracked, word } from "../testing/word.ts";

type Lines = (lines: string[]) => readonly string[];
const isUnder = (l: string): boolean => /^\s*↳ /u.test(l);
const typed = (was: string, now: string): Lines => (all) => all.map((l) => (isUnder(l) ? l : l.replace(was, now)));
const both = (...edits: readonly Lines[]): Lines => (all) => edits.reduce<readonly string[]>((ls, e) => e([...ls]), all);
const note = (on: string, text: string): string => `  ↳ comment on ${on}: ${text}`;
/** A new comment under the line that holds `owner`, after what stands under it. */
const comment = (owner: string, on: string, text = "Which?"): Lines => (all) => {
  let at = all.findIndex((l) => !isUnder(l) && l.includes(owner));
  while (isUnder(all[at + 1] ?? "")) at++;
  return all.toSpliced(at + 1, 0, note(on, text));
};
const done = async (made: Uint8Array, edit: Lines, as: SaveAs = {}): Promise<WordSaved> => {
  const s = await saved(made, edit, as);
  expect(s.problems).toEqual([]);
  return s;
};
/** Each comment: its words, those it stands on, whether it is settled, its answers. */
const said = async (made: Uint8Array): Promise<unknown[]> =>
  (await linesOf(made)).flatMap((l) => l.comments.map((c) => [c.text, c.on, ...(c.settled ? ["settled"] : []), ...c.answers.map((a) => a.text)]));
/** The words between a comment's first mark and its last, those struck in [ ]. */
const range = (xml: string): string =>
  [...(/<w:commentRangeStart\b[^>]*>(.*?)<w:commentRangeEnd\b/su.exec(xml)?.[1] ?? "").matchAll(/<w:(t|delText)\b[^>]*>([^<]*)</gu)].map((m) => (m[1] === "t" ? m[2] : `[${m[2]}]`)).join("");

const DUES = word(para(run("Rent is due ") + commented(3, run("monthly")) + run(".")) + p("We pay a fee now. We pay a fee now.") + table([["Gate", "a fee, a fee"]]) + p("End."), { comments: { 3: "Not yearly?" } });

test("a ↳ line makes a comment, answers it, settles it, opens it again and takes it out", async () => {
  const first = await done(DUES, comment("End.", '"End"', "Of what?"));
  expect(await said(first.file)).toEqual([["Not yearly?", "monthly"], ["Of what?", "End"]]);
  const next = await done(first.file, (all) => all.flatMap((l) => (l.includes("Not yearly?") ? [l.replace("comment #", "resolved #"), `  ↳ reply #${/#(\d+)/u.exec(l)?.[1]}: No.`] : l.includes("Of what?") ? [] : [l])));
  expect(await said(next.file)).toEqual([["Not yearly?", "monthly", "settled", "No."]]);
  const again = await done(next.file, (all) => all.map((l) => l.replace("resolved #", "comment #")));
  expect(await said(again.file)).toEqual([["Not yearly?", "monthly", "No."]]);
});

test("of two threads with the same words an answer goes to the one its number names, and one taken out leaves the other", async () => {
  const two = word(para(commented(3, run("Oats")) + run(" and ") + commented(4, run("rye")) + run(".")), { comments: { 3: "How much?", 4: "How much?" } });
  const lines = ((await laidOut(two)).get("body.md") ?? "").split("\n").filter((l) => l.includes("How much?"));
  const rye = lines.find((l) => l.includes('"rye"')) ?? "";
  const s = await done(two, (all) => all.flatMap((l) => (l === rye ? [l, `  ↳ reply #${/#(\d+)/u.exec(rye)?.[1]}: A sack.`] : isUnder(l) ? [] : [l])));
  expect(await said(s.file)).toEqual([["How much?", "rye", "A sack."]]);
});

describe("the words a new comment names", () => {
  it("that stand several times in the line are refused with a longer quote or a number, which then names one", async () => {
    const s = await saved(DUES, comment("We pay", '"a fee"'));
    expect([s.problems.length, s.told]).toEqual([1, expect.stringMatching(/as comment on "a fee" #2/u)]);
    expect((await said((await done(DUES, comment("We pay", '"a fee" #2'))).file))[1]).toEqual(["Which?", "a fee"]);
    const row = await done(DUES, comment("| Gate", '"a fee" #2'));
    expect(row.xml()).toMatch(/a fee, <\/w:t><\/w:r><w:commentRangeStart/u);
    expect((await saved(DUES, comment("We pay", '"a fee" #3'))).problems).toHaveLength(1);
    expect((await saved(file(p("Oats are dry. The oats are dry in May.")), comment("Oats", '"are dry"'))).told).toMatch(/as comment on "[^"]*are dry[^"]*"/u);
  });
  it("are those the save itself writes, in a line, a cell and a new row", async () => {
    const s = await done(DUES, both(typed("due ", "payable "), comment("Rent is", '"payable"'), typed("| Gate", "| North gate"), under("| North", "| Slip | 3 |", note('"Slip"', "Whose?")), comment("| North", '"North"')));
    expect(await said(s.file)).toEqual([["Which?", "payable"], ["Not yearly?", "monthly"], ["Which?", "North"], ["Whose?", "Slip"]]);
  });
  it("may stand in somebody's pending insertion, which stays one", async () => {
    const hers = file(para(run("Bring ") + tracked("ins", 7, "gloves and a saw") + run(".")));
    const s = await done(hers, comment("Bring", '"a saw"'));
    expect(await said(s.file)).toEqual([["Which?", "a saw"]]);
    expect((await words((await saved(s.file, turned("reject"))).file))).toEqual(["Bring ."]);
  });
  it("that a decision of the same save takes out are refused, and those it puts back are found", async () => {
    const made = file(para(run("Bring ") + tracked("ins", 7, "gloves") + tracked("del", 8, "boots") + run(".")));
    expect((await saved(made, both(turned("reject"), comment("Bring", '"gloves"')))).problems).toHaveLength(1);
    const s = await done(made, both(turned("reject"), comment("Bring", '"boots"')));
    expect(range(s.xml())).toContain("boots");
  });
});

describe("a comment on words that a tracked save strikes", () => {
  const made = file(p("The baker brings bread each day before seven."), p("Prices are fixed."), table([["Loaf", "2"], ["Bun", "1"]]), p("End."));
  const cases: readonly (readonly [string, Lines, string, string, string])[] = [
    ["a part of what is struck", typed(" before seven", ""), "The baker", '"seven"', "seven"],
    ["a whole line", (all) => all.filter((l) => !l.includes("Prices")), "End.", '"Prices"', "Prices"],
    ["a row", (all) => all.filter((l) => !l.includes("| Bun")), "| Loaf", '"Bun"', "Bun"],
  ];
  it("on words that are struck stands on a kept word too, where Word draws it, and Reject leaves it on its words", () =>
    each(cases, async (_, strike, owner, on, word1) => {
      const s = await done(made, both(strike, comment(owner, on)), { tracked: true });
      expect(range(s.xml())).toMatch(new RegExp(`\\[[^\\]]*${word1}`, "u"));
      expect(range(s.xml())).toMatch(/(?:^|\])[^[\]]+/u);
      // Inside the deletion, Word's Accept would take the comment along.
      expect(s.xml()).not.toMatch(/<w:del [^>]*[^>/]>(?:(?!<\/w:del>).)*<w:comment(?:RangeEnd|Reference)/su);
      const back = await saved(s.file, turned("reject", "your "));
      expect(await words(back.file)).toEqual(await words(made));
      expect(JSON.stringify(await said(back.file))).toContain(word1);
    }));
  it("is refused in a direct save, whose words are gone", async () => {
    const s = await saved(made, both(typed(" before seven", ""), comment("The baker", '"seven"')));
    expect(s.problems).toHaveLength(1);
  });
  it("that was there before stays, and the save names the word it stands on now", async () => {
    const s = await done(DUES, typed(" monthly", ""), { tracked: true });
    expect(range(s.xml())).toContain("[");
    expect(await said((await saved(s.file, turned("reject"))).file)).toEqual([["Not yearly?", "monthly"]]);
    expect(await said((await saved(s.file, turned("accept"))).file)).toHaveLength(1);
  });
});

test("a line under another that no form of a ↳ line has is put back as it was, and said", async () => {
  const s = await done(DUES, (all) => all.flatMap((l) => (l.includes("End.") ? [l, "  ↳ hold this"] : [l])));
  expect([s.notes, partOf(s.file) === partOf(DUES), s.told.includes("↳")]).toEqual([["attach_restored"], true, true]);
});

test("a comment goes with its line, and one that a decision or a direct save takes along is told", async () => {
  const gone = await done(DUES, (all) => all.filter((l) => !l.includes("Rent is") && !l.includes("Not yearly")));
  expect(await said(gone.file)).toEqual([]);
  const inside = word(para(run("Bring") + tracked("ins", 7, " HERE") + run(".")).replace(run(" HERE"), commented(3, run(" gloves"))), { comments: { 3: "Whose?" } });
  const s = await done(inside, turned("reject"));
  expect([await said(s.file), s.told.includes("Whose?")]).toEqual([[], true]);
});

test("new comments carry the saver's name and initials", async () => {
  const names = async (as: SaveAs): Promise<string[]> => [...partOf((await done(file(p("End.")), comment("End.", '"End"'), as)).file, "/word/comments.xml").matchAll(/<w:comment [^>]*w:author="([^"]*)"[^>]*w:initials="([^"]*)"/gu)].flatMap((m) => [m[1] ?? "", m[2] ?? ""]);
  expect(await names({ author: "Odo Pelt" })).toEqual(["Odo Pelt", "OP"]);
});
