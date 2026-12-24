// Which letters under a box are hidden, by what the page still shows of each: a small mark goes with the letters beside
// it, and a page that cannot be drawn in time is told by the list of its drawing.
import { expect, test } from "vitest";
import { lettersUnder } from "./covers.ts";
import { imageObject, pathObject, runChars } from "./testing/engine.ts";

const BOX = { x0: 60, top: 80, x1: 300, bottom: 110 };
const page = { page: 1, w: 612, h: 792, chars: runChars({ text: "Berth 4.", x: 72, baseline: 100, obj: 0 }), objects: [pathObject(0, BOX, null), pathObject(1, BOX, "#ffffff")] };
const LETTERS = [0, 1, 2, 3, 4, 6, 7];

const hidden = async (stillShown: (n: number) => Promise<readonly (number | null)[]>, on = page): Promise<number[]> =>
  [...(await lettersUnder(on, { stillShown: (_, letters) => stillShown(letters.length) })).covered].filter((i) => LETTERS.includes(i));

test("a letter that still shows is not hidden, and a stop with no ink of its own goes with the letters beside it", async () => {
  expect(await hidden((n) => Promise.resolve(Array.from({ length: n }, (_, k) => (k === n - 1 ? null : 1))))).toEqual([]);
  expect(await hidden((n) => Promise.resolve(Array.from({ length: n }, (_, k) => (k === n - 1 ? null : 0))))).toEqual(LETTERS);
});

test("a page that is not drawn in time is told by the list of its drawing", async () => {
  expect(await hidden(() => Promise.reject(new Error("passed its deadline")))).toEqual(LETTERS);
});

test("a picture is not said to hide letters whose typeface is not in the file, as it may be see-through there; a filled box is", async () => {
  const none = (n: number): Promise<readonly null[]> => Promise.resolve(Array.from({ length: n }, () => null));
  expect(await hidden(none, { ...page, objects: [pathObject(0, BOX, null), imageObject(1, BOX)] })).toEqual([]);
  expect(await hidden(none)).toEqual(LETTERS);
});
