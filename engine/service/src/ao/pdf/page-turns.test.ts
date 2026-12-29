import { expect, test } from "vitest";
import { askedOn, turnOf } from "./page-turns.ts";

test("a page line's words ask for a turn as people write it, and words that are none or two are not read as one", () => {
  const turns = { "turn right": 90, "Turned left": 270, "turn 90\u00b0 left": 270, "turn -90": 270, "rotate by 180 degrees": 180, "rotated 90 degrees counter-clockwise": 270, "a quarter turn to the left": 270, "turn upside down": 180, "turn 0": 0 };
  expect(Object.keys(turns).map(turnOf)).toEqual(Object.values(turns));
  for (const words of ["landscape", "right", "90", "turn", "turn 45", "turn right left", "turn over 90", "turn right and stamp it"]) expect([words, turnOf(words)]).toEqual([words, null]);
});

test("what a page line says beyond the words it was laid out with is what it asks for", () => {
  const laid = 'page 3 \u00b7 Letter portrait \u00b7 4 words: "Comfrey \u00b7 beds and paths"';
  for (const [line, asked] of [
    [laid, []],
    ["page 1 \u00b7 Letter portrait", []],
    [`${laid} \u00b7 turn right`, ["turn right"]],
    ['page 3 \u00b7 Letter portrait \u00b7 turn right \u00b7 4 words: "Comfrey \u00b7 beds and paths"', ["turn right"]],
    ["page 3 turn 90", ["turn 90"]],
    [`${laid} # the plan`, []],
    ["page 3 \u00b7 Letter landscape", ["Letter landscape"]],
  ] as const)
    expect(askedOn(line, laid)).toEqual(asked);
});
