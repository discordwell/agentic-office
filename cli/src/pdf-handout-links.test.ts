// A handout keeps the links of its slides, each over its own words: a web link opens its address, and a link to another
// slide goes to the page that slide is on. Seen through a stand-in soffice.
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
/** A link over the slide's left half, foot to top. */
const link = (opens: string): string =>
  `<< /Type /Annot /Subtype /Link /Border [0 0 0] /Rect [0 0 480 540] /QuadPoints [0 540 480 540 0 0 480 0] ${opens} >>`;

it("sets each slide's links over its words on the sheet", async () => {
  const office = cannedSoffice([
    textPdf([
      { lines: ["Raku 1"], size: SIZE, keys: ` /Annots [${link("/A << /S /URI /URI (https://example.com/raku) >>")}]` },
      // The third page is object 5 of the file.
      { lines: ["Raku 2"], size: SIZE, keys: ` /Annots [${link("/Dest [5 0 R /Fit]")}]` },
      { lines: ["Raku 3"], size: SIZE },
    ]),
  ]);
  const path = besides({ "raku.pptx": rakuDeck([["one"], ["two"], ["three"]]) })["raku.pptx"] ?? "";
  const made = join(dirname(path), "handout.pdf");
  expect((await runAo(["new", made, "--from", `${path} · 2 slides a page`], office.env)).exit).toBe(0);
  const [first, second] = await sheetsOf(made);
  expect(first?.links.map((l) => l.opens)).toEqual(["https://example.com/raku", 2]);
  expect(second?.links).toEqual([]);
  const outlines = [...(first?.ops ?? "").matchAll(/([-\d.]+) ([-\d.]+) ([-\d.]+) ([-\d.]+) re S/gu)].map((m) => m.slice(1).map(Number));
  first?.links.forEach(({ rect }, i) => {
    const [x = 0, y = 0, w = 0, h = 0] = outlines[i] ?? [];
    const off = [x, y, x + w / 2, y + h].map((v, k) => Math.abs(v - (rect[k] ?? 0)));
    expect(Math.max(...off)).toBeLessThan(0.1);
  });
}, 60_000);
