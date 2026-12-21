// A slide on a handout fills the outline drawn round it, to a tenth of a point, whatever the scale it is set at. Seen
// through a stand-in soffice.
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { rakuDeck } from "./testing/notes-deck.ts";
import { besides, removeFolders, textPdf } from "./testing/page-files.ts";
import { sheetsOf } from "./testing/pdf-sheets.ts";

afterEach(() => {
  removeFolders();
  removeCanned();
});

const SIZE = [960, 540] as const;

it.each(["1 slide", "2 slides", "3 slides", "6 slides", "9 slides"])("fills the outline of each slide, %s a page", async (count) => {
  const office = cannedSoffice([textPdf([{ lines: ["Raku 1"], size: SIZE }, { lines: ["Raku 2"], size: SIZE }])]);
  const path = besides({ "raku.pptx": rakuDeck([["one"], ["two"]]) })["raku.pptx"] ?? "";
  const made = join(dirname(path), "handout.pdf");
  expect((await runAo(["new", made, "--from", `${path} · ${count} a page`], office.env)).exit).toBe(0);
  const ops = (await sheetsOf(made)).map((s) => s.ops).join("\n");
  const numbers = (re: RegExp): number[][] => [...ops.matchAll(re)].map((m) => (m[1] ?? "").split(" ").map(Number));
  const slides = numbers(/q ([-\d. ]+) cm \/S\d+ Do/gu);
  const outlines = numbers(/([-\d. ]+) re S/gu);
  expect([slides.length, outlines.length]).toEqual([2, 2]);
  slides.forEach(([sx = 0, , , sy = 0, x = 0, y = 0], i) => {
    const [left = 0, foot = 0, width = 0, height = 0] = outlines[i]?.slice(-4) ?? [];
    const off = [x - left, y - foot, x + sx * SIZE[0] - (left + width), y + sy * SIZE[1] - (foot + height)];
    expect(Math.max(...off.map(Math.abs))).toBeLessThan(0.1);
  });
}, 60_000);
