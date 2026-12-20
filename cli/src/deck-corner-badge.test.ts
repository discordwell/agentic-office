// A small picture in a corner of the slide, beside the title as a badge or logo sits, is placed, not a stray picture
// of the content area: no ⚑ says the area is empty on its left or offers to centre it. A lone photo against one side
// of an empty content area still gets that ⚑.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { framedSquarePng } from "./testing/png.ts";

afterEach(removeCopies);

/** A new deck whose layout `places` takes the slide's lines, with a picture at `box`. */
async function deck(name: string, places: string, lines: string, box: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(dirname(file), "badge.png"), framedSquarePng(60, 10, 50));
  const layout =
    new RegExp(`^- "([^"]+)": ${places} · `, "mu").exec(readFileSync(join(`${file}.ao`, "theme.md"), "utf8"))?.[1] ??
    "";
  writeFileSync(
    join(`${file}.ao`, "slides", "02.md"),
    `# slide · layout "${layout}"\n${lines}picture · ${box}: badge.png\n  alt: Wherry board badge\n`,
  );
  expect((await ao("save", file)).exit).toBeLessThanOrEqual(1);
  return readFileSync(slidePath(file, 2), "utf8");
}

it("names no empty side of the content area for a badge in the slide's corner", async () => {
  const slide = await deck(
    "Cobbold crossings.pptx",
    "title, content",
    "title: Cobbold crossings\ncontent:\n  • Twelve sailings a day from Ossory pier\n",
    "x 12.00 y 0.30 w 0.80 h 0.80",
  );
  expect(slide).toMatch(/^\{[a-z0-9]+\} picture .*· x 12\.00 y 0\.30 w 0\.80 h 0\.80/mu);
  expect(slide).not.toMatch(/of the content area empty on its/u);
});

it("still names the empty side of the content area beside a lone photo", async () => {
  const slide = await deck(
    "Cobbold pier.pptx",
    "title",
    "title: Cobbold pier\n",
    "x 0.60 y 2.00 w 4.00 h 4.00",
  );
  expect(slide).toMatch(/⚑ [\d.]+ in of the content area empty on its right; centred, it sits at x/u);
});
