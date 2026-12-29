// SVG path data as absolute segments (SVG 2, section 9.3), against paths worked out by hand. K is the handle of a
// quarter circle Bezier of radius 1, 4/3 tan(pi/8).
import { expect, test } from "vitest";
import { parsePathData, type Segment } from "./path-data.ts";

const K = 0.5522847498307936;

/** Segments with every number to 9 places, so a worked value and a computed one compare equal. */
const rounded = (segments: readonly Segment[]): unknown[] =>
  segments.map((s) => s.map((v) => (typeof v === "number" ? Number(v.toFixed(9)) + 0 : v)));
const parsed = (d: string): unknown[] => rounded(parsePathData(d));

/** Each path as it is read, against the segments worked out for it. */
const reads = (cases: readonly (readonly [d: string, segments: readonly Segment[]])[]): void => {
  for (const [d, segments] of cases) expect([d, ...parsed(d)]).toEqual([d, ...rounded(segments)]);
};

test("numbers and arc flags that run together are told apart, and exponents read", () => {
  reads([
    ["M1.5.5l1-1L.5-.5M1e1 2E-1", [["M", 1.5, 0.5], ["L", 2.5, -0.5], ["L", 0.5, -0.5], ["M", 10, 0.2]]],
    // A quarter turn of radius 1 from (2,2) to (3,3) in the positive direction: centre (2,3).
    ["M2 2a1 1 0 011 1", [["M", 2, 2], ["C", 2 + K, 2, 3, 3 - K, 3, 3]]],
  ]);
});

test("relative commands, implicit repeats and what follows a close stand where the path is", () => {
  reads([
    ["m1 1 2 0 0 2z m1 1h2v2H1V1", [["M", 1, 1], ["L", 3, 1], ["L", 3, 3], ["Z"], ["M", 2, 2], ["L", 4, 2], ["L", 4, 4], ["L", 1, 4], ["L", 1, 1]]],
    ["M1 1L2 1Zl0 1", [["M", 1, 1], ["L", 2, 1], ["Z"], ["M", 1, 1], ["L", 1, 2]]],
  ]);
});

test("S and T reflect the handle of the curve before them, and Q is the cubic with handles two thirds of the way to its control", () => {
  const smooth: Segment[] = [["M", 0, 0], ["C", 1, 0, 2, 1, 2, 2], ["C", 2, 3, 3, 4, 4, 4]];
  // T's control is Q's, (3,0), reflected through (3,3): (3,6).
  const quadratic: Segment[] = [["M", 0, 0], ["C", 2, 0, 3, 1, 3, 3], ["C", 3, 5, 4, 6, 6, 6]];
  reads([
    ["M0 0C1 0 2 1 2 2S3 4 4 4", smooth],
    ["M0 0c1 0 2 1 2 2s1 2 2 2", smooth],
    ["M0 0L1 1S2 2 3 1", [["M", 0, 0], ["L", 1, 1], ["C", 1, 1, 2, 2, 3, 1]]],
    ["M0 0Q3 0 3 3T6 6", quadratic],
    ["m0 0q3 0 3 3t3 3", quadratic],
  ]);
});

test("an arc is quarter curves, its radius grown until it spans its ends, a line where it has none and nothing where it ends at its start", () => {
  const h = 10 * K;
  reads([
    ["M2 12a10 10 0 1 0 20 0a10 10 0 1 0-20 0", [["M", 2, 12], ["C", 2, 12 + h, 12 - h, 22, 12, 22], ["C", 12 + h, 22, 22, 12 + h, 22, 12], ["C", 22, 12 - h, 12 + h, 2, 12, 2], ["C", 12 - h, 2, 2, 12 - h, 2, 12]]],
    // Radius 2 about (2,0), through (2,-2) in the positive direction.
    ["M0 0A1 1 0 0 1 4 0", [["M", 0, 0], ["C", 0, -2 * K, 2 - 2 * K, -2, 2, -2], ["C", 2 + 2 * K, -2, 4, -2 * K, 4, 0]]],
    ["M0 0a0 5 0 0 1 3 4", [["M", 0, 0], ["L", 3, 4]]],
    ["M1 1A2 2 0 0 1 1 1L2 2", [["M", 1, 1], ["L", 2, 2]]],
  ]);
});

test("path data that SVG stops drawing at is refused", () => {
  for (const d of ["L1 1", "M1", "M1 1a1 1 0 2 1 2 2", "M1 1Z 2 2", "M1 1X2 2"]) expect(() => parsePathData(d)).toThrow(`path data "${d}"`);
});
