// Pictures added on several slides in one save: each slide shows the image its own line names, and one image on two
// slides is one part of the file.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterAll, expect, test } from "vitest";
import { DEFAULT_LIMITS, openPackage, partBytes } from "@agentic-office/service/core";
import { ao, pieceAdded } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { deckOf, pointSlide, savedDeck } from "./testing/foot.ts";
import { framedSquarePng } from "./testing/png.ts";

afterAll(removeCopies);

const IMAGES = { "ferry.png": framedSquarePng(40, 4, 35), "tide.png": framedSquarePng(40, 4, 20) };

/** The media part each slide's picture shows, and the image file with the same bytes. */
function shown(file: string): { part: string; image: string | undefined }[] {
  const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!o.ok) throw new Error(o.refusal.reason);
  return savedDeck(file).deck.slides.flatMap((s) =>
    s.pieces.flatMap((p) => {
      const part = p.picture?.media ?? null;
      if (part === null) return [];
      const b = partBytes(o.doc, part);
      const image = Object.entries(IMAGES).find(
        ([, bytes]) => b?.ok === true && Buffer.compare(b.bytes, bytes) === 0,
      );
      return [{ part, image: image?.[0] }];
    }),
  );
}

test("two images added in one save are each on the slide whose line names it, and the same one twice is one part", async () => {
  const file = await deckOf("ferry.pptx", [
    pointSlide("Ferry stop"),
    pointSlide("Tide table"),
    pointSlide("Winter tyres"),
  ]);
  for (const [name, bytes] of Object.entries(IMAGES)) writeFileSync(join(dirname(file), name), bytes);
  const line = (n: number, name: string): void =>
    pieceAdded(file, n, `picture · x 0.60 y 5.00 w 1.00 h 1.00: ${name}\n  alt: A drawing`);
  line(2, "ferry.png");
  line(3, "tide.png");
  line(4, "ferry.png");
  expect(await ao("save", file)).toMatchObject({ exit: 0 });
  const slides = shown(file);
  expect(slides.map((s) => s.image)).toEqual(["ferry.png", "tide.png", "ferry.png"]);
  expect(slides[2]?.part).toBe(slides[0]?.part);
  expect(slides[1]?.part).not.toBe(slides[0]?.part);
});
