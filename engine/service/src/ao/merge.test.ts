// Edits to the body's files are laid onto a fresh layout as edits to one text, since the layout can cut it elsewhere.
import { expect, test } from "vitest";
import { mergeFiles } from "./merge.ts";

const [A, B] = ["body/01-a.md", "body/02-b.md"];
const BASE = new Map([[A, "{aaaaa1} One.\n{aaaaa2} Two.\n"], [B, "{aaaaa3} Three.\n{aaaaa4} Four.\n"]]);
const merged = (file: string, mine: string, fresh: readonly (readonly [string, string])[]): unknown[] => {
  const m = mergeFiles(BASE, new Map(BASE).set(file, mine), new Map(fresh));
  return [[...m.texts], m.lost];
};

test("edits land in the file that holds their line now, or are named by the line that stands there where the file changed it", () => {
  expect(merged(B, "{aaaaa3} Three, mine.\n{aaaaa4} Four.\n", [[A, "{bbbbb1} One.\n{bbbbb2} Two.\n{bbbbb3} Three.\n"], [B, "{bbbbb4} Four.\n"]])).toEqual([[[A, "{bbbbb1} One.\n{bbbbb2} Two.\n{bbbbb3} Three, mine.\n"]], []]);
  const one = "{bbbbb1} One.\n{bbbbb2} Two.\n{bbbbb3} Three.\n{bbbbb4} Four.\n";
  expect(merged(A, "Nought.\n{aaaaa1} One.\n{aaaaa2} Two.\n", [["body.md", one]])).toEqual([[["body.md", `Nought.\n${one}`]], []]);
  const theirs = "{bbbbb2} Two.\n{bbbbb3} Three.\n{bbbbb4} Four, theirs.\n";
  expect(merged(B, "{aaaaa3} Three.\n{aaaaa4} Four, mine.\n", [[A, "{bbbbb1} One.\n"], [B, theirs]])).toEqual([[], [{ file: B, line: 3, yours: "Four, mine.", now: "Four, theirs." }]]);
  // Two lines typed over, between which the file has one more now.
  expect(merged(B, "{aaaaa3} Three and four.\n", [["body.md", one.replace("{bbbbb4}", "{bbbbb5} Theirs.\n{bbbbb4}")]])).toEqual([[], [{ file: "body.md", line: 3, yours: "Three and four.", now: "Three. Theirs." }]]);
});
