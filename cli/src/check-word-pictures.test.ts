// ao check on a Word file with a picture drawn out of its own shape or wider than its page, each with the size that
// mends it; and nothing for a picture in its shape, one a little off it, a thin rule, or one the old file drew so.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { pictureWord } from "./testing/printed-pictures.ts";

afterEach(removeCopies);

async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

/** The start of a PNG of this many pixels, which tells its size. */
function png(w: number, h: number): Uint8Array {
  const b = new Uint8Array(33);
  b.set([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52]);
  const v = new DataView(b.buffer);
  v.setUint32(16, w);
  v.setUint32(20, h);
  return b;
}
const drawn = (pixels: readonly [number, number], size: readonly [number, number]): string =>
  pictureWord("Pier.docx", "The pier at dusk.", [{ name: "pier.png", bytes: png(...pixels) }], size);

it("names a picture drawn out of its own shape, with a size in it", async () => {
  const now = drawn([800, 600], [300, 150]);
  const said = '- the picture "A swatch": it is drawn 1.5 times as wide as its own shape. Make it 200 by 150 pt, which is its own shape.';
  expect(await findings(now)).toEqual([said]);
  expect(await findings(now, drawn([800, 600], [200, 150]))).toEqual([said]);
  expect(await findings(now, copied(now, "was.docx"))).toEqual([]);
  expect(await findings(drawn([600, 600], [100, 200]))).toEqual([
    '- the picture "A swatch": it is drawn twice as high as its own shape. Make it 100 by 100 pt, which is its own shape.',
  ]);
});

it("names a picture wider than its page, with the width of the page's text", async () => {
  expect(await findings(drawn([1600, 800], [1200, 600]))).toEqual([
    '- the picture "A swatch": it is 1200 pt wide on a page of 595 pt, so it runs off the page. Make it 451 by 226 pt, as wide as the page\'s text.',
  ]);
});

it("says nothing of a picture in its shape, a little off it, or of a rule", async () => {
  expect(await findings(drawn([800, 600], [200, 150]))).toEqual([]);
  expect(await findings(drawn([800, 600], [208, 150]))).toEqual([]);
  expect(await findings(drawn([600, 4], [451, 2]))).toEqual([]);
  // One turned by a note in the photo has its sides the other way round.
  expect(await findings(drawn([600, 800], [200, 150]))).toEqual([]);
});

it("names a photo put into a frame of the other way round, and not one that says it lies on its side", async () => {
  const photo = (held: number, size: readonly [number, number]): string =>
    pictureWord("Pier.docx", "The pier at dusk.", [{ name: "pier.jpg", bytes: readFileSync(new URL(`./testing/pictures/held-${held}.jpg`, import.meta.url)) }], size);
  expect(await findings(photo(1, [150, 200]))).toEqual([
    '- the picture "A swatch": it is drawn 1.8 times as high as its own shape. Make it 150 by 113 pt, which is its own shape.',
  ]);
  // Stored 120 by 160, and seen 160 by 120.
  expect(await findings(photo(6, [200, 150]))).toEqual([]);
  expect(await findings(photo(1, [200, 150]))).toEqual([]);
});
