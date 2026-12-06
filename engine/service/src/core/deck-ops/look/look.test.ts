// fillCrop: an image wider than its frame loses equal strips left and right, a taller one top and bottom, so the
// shown part has the frame's aspect; one of the frame's aspect is not cropped.
import { describe, expect, test } from "vitest";
import { fillCrop } from "./index.ts";

const shown = (frame: { w: number; h: number }, image: { w: number; h: number }): number => {
  const c = fillCrop(frame, image);
  return (image.w * (1 - (c.l + c.r) / 100_000)) / (image.h * (1 - (c.t + c.b) / 100_000));
};

describe("fillCrop", () => {
  test("a wider image is cropped left and right, equally, to the frame's aspect", () => {
    const c = fillCrop({ w: 300, h: 200 }, { w: 800, h: 300 });
    expect(c.t + c.b).toBe(0);
    expect(c.l).toBe(c.r);
    expect(shown({ w: 300, h: 200 }, { w: 800, h: 300 })).toBeCloseTo(1.5, 3);
  });
  test("a taller image is cropped top and bottom, equally, to the frame's aspect", () => {
    const c = fillCrop({ w: 300, h: 200 }, { w: 30, h: 60 });
    expect(c.l + c.r).toBe(0);
    expect(c.t).toBe(c.b);
    expect(shown({ w: 300, h: 200 }, { w: 30, h: 60 })).toBeCloseTo(1.5, 3);
  });
  test("an image of the frame's aspect is not cropped", () => {
    expect(fillCrop({ w: 567, h: 378 }, { w: 48, h: 32 })).toEqual({ l: 0, t: 0, r: 0, b: 0 });
  });
});
