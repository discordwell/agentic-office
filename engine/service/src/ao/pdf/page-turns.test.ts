// The turn a page line asks for in the words people write it with, and what a page line says beyond its own words.
import { describe, expect, it } from "vitest";
import { askedOn, turnOf } from "./page-turns.ts";

describe("the turn a page line's words ask for", () => {
  it.each([
    ["turn right", 90],
    ["turn left", 270],
    ["turn over", 180],
    ["Turned right", 90],
    ["turn 90", 90],
    ["turn right 90", 90],
    ["turn 90° left", 270],
    ["turn -90", 270],
    ["rotate right", 90],
    ["rotate by 180 degrees", 180],
    ["rotated 90 degrees counter-clockwise", 270],
    ["turn clockwise", 90],
    ["anticlockwise", 270],
    ["turn upside down", 180],
    ["a quarter turn to the left", 270],
    ["half turn", 180],
    ["turn 0", 0],
  ])("%s", (words, turn) => {
    expect(turnOf(words)).toBe(turn);
  });

  it.each(["blank", "landscape", "right", "90", "turn", "turn 45", "turn right left", "turn over 90", "turn right and stamp it", "3 slides a page"])(
    "is not read in: %s",
    (words) => {
      expect(turnOf(words)).toBeNull();
    },
  );
});

it("finds what a page line says beyond the words it was laid out with", () => {
  const laid = 'page 3 · Letter portrait · 4 words: "Comfrey · beds and paths"';
  const asked = (line: string): string[] => askedOn(line, laid);
  expect([
    asked(laid),
    asked("page 1 · Letter portrait"),
    asked(""),
    asked(`${laid} · turn right`),
    asked(`${laid} turn right`),
    asked('page 3 · Letter portrait · turn right · 4 words: "Comfrey · beds and paths"'),
    asked("page 3 turn 90"),
    asked(`${laid} # the plan`),
    asked("page 3 · Letter landscape"),
  ]).toEqual([[], [], [], ["turn right"], ["turn right"], ["turn right"], ["turn 90"], [], ["Letter landscape"]]);
});
