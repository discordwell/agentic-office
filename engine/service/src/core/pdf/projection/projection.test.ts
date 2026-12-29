// What a reader is told of a page beside its words: a blank choice, what lies under a black box, where on the page a
// field is, and each field's name drawn in its own box on the page's picture.
import { expect, test } from "vitest";
import { kindText } from "@agentic-office/contracts/pdf-view";
import { imageObject, pathObject } from "../read/testing/engine.ts";
import { FB, formOf } from "../testing/form.ts";
import { drawMarks } from "./marks.ts";
import { decodePng, encodePng, fieldLine, pageView, placeOf, spansText } from "./index.ts";

test("a blank choice is shown as one, among the choices and as the value", async () => {
  const { field, model } = await formOf({ boxes: [{ name: "State", at: [100, 100, 200, 118], keys: "/FT /Ch /Ff 131072 /Opt [( ) (AK) (AL)] /V ( )", held: " " }] });
  const line = fieldLine(field("State"), model, new Map(), FB);
  expect([kindText(line, FB), line.shown]).toEqual(['one of: "", AK, AL (drop-down)', '""']);
});

test("a black box over a picture is told to leave the picture in the file", async () => {
  const { model } = await formOf({
    boxes: [],
    objects: [imageObject(0, { x0: 100, top: 300, x1: 400, bottom: 520 }), pathObject(1, { x0: 180, top: 420, x1: 300, bottom: 450 }, "#000000")],
    runs: [{ text: "Figure 3. The north gate", x: 100, baseline: 540 }],
  });
  expect(pageView(model, 0, FB, true).boxes.map((b) => b.words)).toEqual([expect.stringContaining("whose pixels under the box stay in the file")]);
});

test("pages are written as spans, and a place by the fifths of the page it lies in", () => {
  expect([[1, 2, 3, 5, 7, 8], [4], []].map(spansText)).toEqual(["1-3,5,7-8", "4", ""]);
  expect([[10, 20], [152.7, 209.1], [754, 761]].map(([top = 0, bottom = 0]) => placeOf({ x0: 0, top, x1: 9, bottom }, 792))).toEqual(["top", "top to upper", "bottom"]);
});

test("each field's name is drawn inside its own box of the page's picture, and the picture is stored as it is", () => {
  const p = { width: 1000, height: 300, rgb: new Uint8Array(1000 * 300 * 3).fill(255) };
  const row = (top: number) => ({ x0: 100, top, x1: 400, bottom: top + 15 });
  drawMarks(p, { clip: { x0: 0, top: 0, x1: 1000, bottom: 300 }, scale: 1 }, [
    { anchor: "ab2cde", kind: "field", rect: row(100) },
    { anchor: "fg3hjk", kind: "field", rect: row(115) },
  ]);
  /** Whether anything is drawn in these rows of the picture, clear of the boxes' outlines. */
  const inked = (y0: number, y1: number): boolean => {
    for (let y = y0; y <= y1; y++) if (p.rgb.subarray((y * 1000 + 103) * 3, (y * 1000 + 397) * 3).some((v) => v !== 255)) return true;
    return false;
  };
  expect([inked(70, 97), inked(102, 113), inked(117, 128)]).toEqual([false, true, true]);
  expect(decodePng(encodePng(p))).toEqual(p);
});
