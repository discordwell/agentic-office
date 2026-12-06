// Group transforms and their inverse, with expected boxes worked by hand from the rule: scale and offset
// from the child space, then the group's flips about its centre, then its rotation.
import type { Box, Emu } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import type { Xfrm } from "../pml/index.ts";
import { memberBox, memberMove, memberPlace } from "./index.ts";

const xf = (
  x: number,
  y: number,
  cx: number,
  cy: number,
  more: Partial<Omit<Xfrm, "x" | "y" | "cx" | "cy">> = {},
): Xfrm => ({
  x: x as Emu,
  y: y as Emu,
  cx: cx as Emu,
  cy: cy as Emu,
  rot: 0,
  flipH: false,
  flipV: false,
  child: null,
  ...more,
});
const child = (x: number, y: number, cx: number, cy: number): Xfrm["child"] => ({
  x: x as Emu,
  y: y as Emu,
  cx: cx as Emu,
  cy: cy as Emu,
});
const bx = (x: number, y: number, w: number, h: number): Box => ({
  x: x as Emu,
  y: y as Emu,
  w: w as Emu,
  h: h as Emu,
});

// A group at (1000, 1000), 2000 by 1000, whose child space is (0, 0), 1000 by 500: twice the size.
const DOUBLE = xf(1000, 1000, 2000, 1000, { child: child(0, 0, 1000, 500) });
const MEMBER = xf(100, 100, 200, 100);

describe("a member's box on the slide", () => {
  test("scales and offsets from the child space", () => {
    // x = 1000 + 100 × 2, y = 1000 + 100 × 2, the size doubled.
    expect(memberBox([DOUBLE], MEMBER)).toEqual(bx(1200, 1200, 400, 200));
  });

  test("a flipped group mirrors it about the group's centre", () => {
    // Centre x 2000: 1200..1600 mirrors to 2400..2800.
    expect(memberBox([{ ...DOUBLE, flipH: true }], MEMBER)).toEqual(bx(2400, 1200, 400, 200));
    // Centre y 1500: 1200..1400 mirrors to 1600..1800.
    expect(memberBox([{ ...DOUBLE, flipV: true }], MEMBER)).toEqual(bx(1200, 1600, 400, 200));
  });

  test("a group turned a quarter turns it about the group's centre", () => {
    // About (2000, 1500), clockwise with y down: (x, y) to (2000 - (y - 1500), 1500 + (x - 2000)).
    expect(memberBox([{ ...DOUBLE, rot: 90 }], MEMBER)).toEqual(bx(2100, 700, 200, 400));
  });

  test("nested groups apply the innermost first", () => {
    const inner = xf(0, 0, 500, 250, { child: child(0, 0, 1000, 500) });
    // Inner halves it to (50, 50) 100 by 50; DOUBLE doubles that to (1100, 1100) 200 by 100.
    expect(memberBox([inner, DOUBLE], MEMBER)).toEqual(bx(1100, 1100, 200, 100));
  });
});

describe("a member's move and place through its groups", () => {
  for (const [name, groups] of [
    ["a scaled group", [DOUBLE]],
    ["a flipped group", [{ ...DOUBLE, flipH: true, flipV: true }]],
    ["a turned group", [{ ...DOUBLE, rot: 90 }]],
    ["nested flipped groups", [xf(0, 0, 500, 500, { flipH: true }), { ...DOUBLE, flipV: true }]],
  ] as const) {
    test(`moves the way it was asked on the slide, in ${name}`, () => {
      const before = memberBox(groups, MEMBER);
      const [x, y] = memberMove(groups, MEMBER, 300, -200);
      const after = memberBox(groups, { ...MEMBER, x: x as Emu, y: y as Emu });
      expect(after).toEqual(bx(before.x + 300, before.y - 200, before.w, before.h));
    });

    test(`lands on the asked box, in ${name}`, () => {
      const target = bx(1500, 1300, 600, 400);
      const placed = memberPlace(groups, MEMBER, target);
      if (placed === null) throw new Error("refused");
      expect(memberBox(groups, { ...MEMBER, ...placed })).toEqual(target);
    });
  }

  test("a group turned by other than a quarter refuses a place", () => {
    expect(memberPlace([{ ...DOUBLE, rot: 30 }], MEMBER, bx(0, 0, 10, 10))).toBeNull();
  });
});
