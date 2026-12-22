// How a column's cells stand by where their words start and end on the page, in points.
import { describe, expect, it } from "vitest";
import type { Span } from "../word-from-pdf/widths.ts";
import { standOf, wordsStand } from "./stand.ts";

const from = (x0: number, wide: number): Span => ({ x0, x1: x0 + wide });
const about = (mid: number, wide: number): Span => ({ x0: mid - wide / 2, x1: mid + wide / 2 });

describe("a column's stand", () => {
  it("is left where its labels start at an outline's steps, each as many steps in as printed", () => {
    const labels = [from(72, 60), from(80, 90), from(80, 70), from(88, 40), from(88, 55), from(80, 64), from(72, 81)];
    const stand = standOf(labels, [from(72, 30)], false);
    expect(stand.align).toBe("left");
    expect(labels.map((l) => wordsStand(l, stand).steps)).toEqual([0, 1, 1, 2, 2, 1, 0]);
    expect(labels.every((l) => wordsStand(l, stand).align === "left")).toBe(true);
  });

  it("is centred where its cells have one middle, right where they end at one place", () => {
    expect(standOf([40, 62, 18, 30].map((w) => about(150, w)), [about(150, 50)], false).align).toBe("centre");
    expect(standOf([40, 62, 18, 30].map((w) => from(200 - w, w)), [from(170, 30)], true).align).toBe("right");
  });

  it("is what its heading says where all its cells are of one width", () => {
    const codes = [from(100, 24), from(100, 24), from(100, 24)];
    expect(standOf(codes, [from(100, 50)], false).align).toBe("left");
    expect(standOf(codes, [from(74, 50)], false).align).toBe("right");
  });
});
