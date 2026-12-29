// A unit a save writes otherwise than the file's own figures have it, apart from its number where they close it up or the
// other way round, is named with what to write.
import { expect, test } from "vitest";
import { unitSpaceLine } from "./unit-space.ts";

/** What a save says that puts `add` under the words `had`, in this file of the folder. */
const said = (had: string, add: string, path = "body.md"): string[] => unitSpaceLine([{ at: `${path} line 2`, text: add }], [[path, had]], [[path, `${had}\n${add}`]]);

test("a unit set otherwise than every figure of the file sets it is named with the figure as the file would have it", () => {
  expect(said("A can costs 15p, a hose 30p.", "Or 18⍽p from April")).toEqual([expect.stringContaining('"18⍽p" (body.md line 2), where the file has "15p": write "18p".')]);
  expect(said("A full can weighs 20 kg", "An empty one weighs 2kg", "slides/03-abc123.md")).toEqual([expect.stringContaining('"2kg" (slides/03-abc123.md line 2), where the file has "20 kg": write "2⍽kg".')]);
});

test("no unit is named that the file has nowhere, has both ways or has anew in every place, and none in an anchor, a look or another word", () => {
  expect(said("The pond holds 40 perch.", "Each weighs 2⍽kg.")).toEqual([]);
  expect(said("One weighs 2kg, one 3 kg.", "Each weighs 2⍽kg.")).toEqual([]);
  expect(unitSpaceLine([{ at: "body.md line 1", text: "One weighs 2⍽kg." }], [["body.md", "One weighs 2kg."]], [["body.md", "One weighs 2⍽kg."]])).toEqual([]);
  expect(said("{abc12p} [indent 12p] Row 12p1 and the 1980s", "{abd34q} We sold 12 plums, 5 in May.")).toEqual([]);
  expect(said("It costs 15p.", "{abd34q} [spaced 18 p] See 12 p.m. and 4 pears.")).toEqual([]);
});
