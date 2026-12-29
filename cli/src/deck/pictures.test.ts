// The colour behind words that stand on a picture is the one a viewer draws, whatever kind of file the picture is.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { expect, test } from "vitest";
import { inkColumns, pixelsOf } from "@agentic-office/deck/ink";
import { jpegMeans } from "@agentic-office/deck/jpeg";
import { interlacedStripPng, stripGif } from "../testing/png.ts";

const WHOLE = { x0: 0, y0: 0, x1: 1, y1: 1 };

/**
 * Pictures as Pillow wrote them, each with a profile of another kind (testing/profiled/make.py), and the colour LittleCMS
 * draws each in. Read without its profile, each but the sRGB one is more than 20 off in a channel.
 */
const PROFILED: Readonly<Record<string, string>> = {
  ...{ "adobe-rgb.jpg": "00AC55", "romm-rgb.png": "CF6942", "cmyk-v4.jpg": "89BAA6", "cmyk-v4-8-bit.jpg": "D989A2" },
  ...{ "grey-dot-gain.jpg": "959595", "rgb-lut.png": "CB527B", "srgb.png": "1F4E79" },
};

test("a picture's colour is the one that the profile in it gives, for RGB, grey and CMYK and each kind of profile", () => {
  for (const [name, rgb] of Object.entries(PROFILED)) {
    const bytes = new Uint8Array(readFileSync(join(import.meta.dirname, "../testing/profiled", name)));
    const got = (name.endsWith(".png") ? pixelsOf(bytes) : jpegMeans(bytes))?.(WHOLE)?.rgb ?? "none";
    const off = [0, 2, 4].map((k) => Math.abs(Number.parseInt(got.slice(k, k + 2), 16) - Number.parseInt(rgb.slice(k, k + 2), 16)));
    expect([name, got, off.every((x) => x <= 3)]).toEqual([name, got, true]);
  }
});

test("what is see-through of a PNG or a GIF is no colour and no ink, and a file that does not read has none", () => {
  for (const bytes of [interlacedStripPng(40, 30), stripGif(40, 30)]) {
    expect(pixelsOf(bytes)?.(WHOLE)).toEqual({ rgb: "1F4E79", cover: 0.75 });
    expect([10, 35].map((x) => inkColumns(bytes)?.top[x])).toEqual([0, -1]);
  }
  expect(pixelsOf(stripGif(40, 30, 12))).toBeNull();
});
