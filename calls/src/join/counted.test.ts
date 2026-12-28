// The two checks behind every join, given files that no right join would make.
import { expect, test } from "vitest";
import { laidOut } from "../compare/compare.ts";
import type { Layout } from "../layout.ts";
import { commented, noteMark, para, run, word, type Made } from "../testing/word.ts";
import { lostWords, strayWords } from "./counted.ts";

const laid = async (body: string, more: Made = {}): Promise<Layout> => {
  const r = await laidOut(word(body, more));
  if (!r.ok) throw new Error(r.refused.said);
  return r.layout;
};
const lines = (...some: readonly string[]): string => some.map((l) => para(run(l))).join("");
const [SWEPT, KEPT] = ["The loft is swept weekly by hand.", "The needles are kept dry by the door."] as const;
const all = { told: () => true, tracked: false, whole: true, met: new Set<never>(), shown: new Set<never>(), talked: [] };

test("a word of theirs that is not in the file is found, in the text, a page head, a note and a comment", async () => {
  const made = (text: string, head: string, note: string, comment: string): Promise<Layout> =>
    laid(para(commented(1, run(text)) + noteMark(1)), { header: para(run(head)), footnotes: { 1: note }, comments: { 1: comment } });
  const old = ["The loft", "The harbour", "By hand.", "Who?"] as const;
  const base = await made(...old);
  for (const at of [0, 1, 2, 3]) {
    const theirs = await made(...(old.map((x, k) => (k === at ? `${x} tarred` : x)) as [string, string, string, string]));
    expect(lostWords({ base, theirs, now: base, file: base, ...all })).toEqual(["tarred"]);
    expect(lostWords({ base, theirs, now: base, file: theirs, ...all })).toEqual([]);
  }
});

test("a word that is not in the file is found though a clash has its line, where the clash does not say it", async () => {
  const base = await laid(lines(SWEPT));
  const theirs = await laid(lines("The loft is swept", "weekly and early by hand."));
  const now = await laid(lines(SWEPT.replace("loft", "shed")));
  const clash = { ...all, base, theirs, now, file: now, met: new Set([...base.lines, ...theirs.lines, ...now.lines]) };
  expect(lostWords({ ...clash, shown: new Set([base, theirs, now].flatMap((l) => l.lines.slice(0, 1))) })).toEqual(["and", "early"]);
  expect(lostWords({ ...clash, shown: clash.met })).toEqual([]);
});

test("a word of theirs that went into another line is found, which the count does not see", async () => {
  const base = await laid(lines(SWEPT, KEPT));
  const theirs = await laid(lines(SWEPT.replace("swept", "swept early"), KEPT));
  const wrong = { base, theirs, now: base, file: await laid(lines(SWEPT, KEPT.replace("dry", "dry early"))), ...all };
  expect(lostWords(wrong)).toEqual([]);
  expect(strayWords(wrong)).toEqual(["early"]);
  expect(strayWords({ ...wrong, file: theirs })).toEqual([]);
});
