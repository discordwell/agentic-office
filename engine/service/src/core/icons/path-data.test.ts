// SVG path data as absolute segments (SVG 2, section 9.3), against paths worked out by hand. K is the handle of a
// quarter circle Bezier of radius 1, 4/3 tan(pi/8).
import { describe, expect, test } from "vitest";
import { parsePathData, type Segment } from "./path-data.ts";

const K = 0.5522847498307936;

/** Segments with every number to 9 places, so a worked value and a computed one compare equal. */
const rounded = (segments: readonly Segment[]): unknown[] =>
  segments.map((s) => s.map((v) => (typeof v === "number" ? Number(v.toFixed(9)) + 0 : v)));
const parsed = (d: string): unknown[] => rounded(parsePathData(d));

describe("path data", () => {
  test("arc flags glued to each other and to the next number", () => {
    // A quarter turn of radius 1 from (2,2) to (3,3) in the positive direction: centre (2,3).
    expect(parsed("M2 2a1 1 0 011 1")).toEqual(
      rounded([
        ["M", 2, 2],
        ["C", 2 + K, 2, 3, 3 - K, 3, 3],
      ]),
    );
  });

  test("numbers that run together and exponents", () => {
    expect(parsed("M1.5.5l1-1L.5-.5M1e1 2E-1")).toEqual(
      rounded([
        ["M", 1.5, 0.5],
        ["L", 2.5, -0.5],
        ["L", 0.5, -0.5],
        ["M", 10, 0.2],
      ]),
    );
  });

  test("relative commands, implicit repeats, and a move after a close", () => {
    expect(parsed("m1 1 2 0 0 2z m1 1h2v2H1V1")).toEqual(
      rounded([
        ["M", 1, 1],
        ["L", 3, 1],
        ["L", 3, 3],
        ["Z"],
        ["M", 2, 2],
        ["L", 4, 2],
        ["L", 4, 4],
        ["L", 1, 4],
        ["L", 1, 1],
      ]),
    );
  });

  test("a line after a close starts its subpath where the closed one started", () => {
    expect(parsed("M1 1L2 1Zl0 1")).toEqual(
      rounded([["M", 1, 1], ["L", 2, 1], ["Z"], ["M", 1, 1], ["L", 1, 2]]),
    );
  });

  test("S reflects the handle of the curve before it, and starts at the point after anything else", () => {
    const want: Segment[] = [
      ["M", 0, 0],
      ["C", 1, 0, 2, 1, 2, 2],
      ["C", 2, 3, 3, 4, 4, 4],
    ];
    expect(parsed("M0 0C1 0 2 1 2 2S3 4 4 4")).toEqual(rounded(want));
    expect(parsed("M0 0c1 0 2 1 2 2s1 2 2 2")).toEqual(rounded(want));
    expect(parsed("M0 0L1 1S2 2 3 1")).toEqual(
      rounded([
        ["M", 0, 0],
        ["L", 1, 1],
        ["C", 1, 1, 2, 2, 3, 1],
      ]),
    );
  });

  test("Q becomes the cubic with handles 2/3 of the way to its control, and T reflects that control", () => {
    // T's control is Q's, (3,0), reflected through (3,3): (3,6).
    const want: Segment[] = [
      ["M", 0, 0],
      ["C", 2, 0, 3, 1, 3, 3],
      ["C", 3, 5, 4, 6, 6, 6],
    ];
    expect(parsed("M0 0Q3 0 3 3T6 6")).toEqual(rounded(want));
    expect(parsed("m0 0q3 0 3 3t3 3")).toEqual(rounded(want));
  });

  test("a full circle of two half arcs is four quarter Beziers", () => {
    const h = 10 * K;
    expect(parsed("M2 12a10 10 0 1 0 20 0a10 10 0 1 0-20 0")).toEqual(
      rounded([
        ["M", 2, 12],
        ["C", 2, 12 + h, 12 - h, 22, 12, 22],
        ["C", 12 + h, 22, 22, 12 + h, 22, 12],
        ["C", 22, 12 - h, 12 + h, 2, 12, 2],
        ["C", 12 - h, 2, 2, 12 - h, 2, 12],
      ]),
    );
  });

  test("radii too small for the chord grow until the arc spans it", () => {
    // Radius 2 about (2,0), through (2,-2) in the positive direction.
    expect(parsed("M0 0A1 1 0 0 1 4 0")).toEqual(
      rounded([
        ["M", 0, 0],
        ["C", 0, -2 * K, 2 - 2 * K, -2, 2, -2],
        ["C", 2 + 2 * K, -2, 4, -2 * K, 4, 0],
      ]),
    );
  });

  test("an arc with a zero radius is a line, and an arc to its own start is nothing", () => {
    expect(parsed("M0 0a0 5 0 0 1 3 4")).toEqual(
      rounded([
        ["M", 0, 0],
        ["L", 3, 4],
      ]),
    );
    expect(parsed("M1 1A2 2 0 0 1 1 1L2 2")).toEqual(
      rounded([
        ["M", 1, 1],
        ["L", 2, 2],
      ]),
    );
  });

  test("data SVG stops drawing at is refused", () => {
    for (const d of ["L1 1", "M1", "M1 1a1 1 0 2 1 2 2", "M1 1Z 2 2", "M1 1X2 2"])
      expect(() => parsePathData(d)).toThrow(`path data "${d}"`);
  });
});
