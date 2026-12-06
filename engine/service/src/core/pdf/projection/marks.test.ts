// A render's field marks in a table: each anchor is drawn in its own box, so the anchor of a row never sits in the row
// above, where an agent picking anchors from the picture fills the wrong row.
import { describe, expect, test } from "vitest";
import { drawMarks } from "./marks.ts";
import type { Pixels } from "./png.ts";

const BLUE = [0x1a, 0x5f, 0xd0];
const blank = (width: number, height: number): Pixels => ({
  width,
  height,
  rgb: new Uint8Array(width * height * 3).fill(255),
});
/** The field-coloured pixels in rows y0 to y1 and columns x0 to x1, inclusive. */
function blue(p: Pixels, x0: number, y0: number, x1: number, y1: number): number {
  let n = 0;
  for (let y = y0; y <= y1; y++)
    for (let x = x0; x <= x1; x++) {
      const i = (y * p.width + x) * 3;
      if (p.rgb[i] === BLUE[0] && p.rgb[i + 1] === BLUE[1] && p.rgb[i + 2] === BLUE[2]) n++;
    }
  return n;
}

describe("field marks in a table of rows", () => {
  test("each row's anchor is drawn inside its own box, none in the row above", () => {
    const p = blank(1000, 300);
    const row = (top: number) => ({ x0: 100, top, x1: 400, bottom: top + 15 });
    drawMarks(p, { clip: { x0: 0, top: 0, x1: 1000, bottom: 300 }, scale: 1 }, [
      { anchor: "ab2cde", kind: "field", rect: row(100) },
      { anchor: "fg3hjk", kind: "field", rect: row(115) },
    ]);
    // Inside each box, clear of its 2-pixel outline: an anchor's ink. Above the first box: nothing.
    expect(blue(p, 103, 102, 397, 113)).toBeGreaterThan(0);
    expect(blue(p, 103, 117, 397, 128)).toBeGreaterThan(0);
    expect(blue(p, 90, 70, 410, 97)).toBe(0);
  });
});
