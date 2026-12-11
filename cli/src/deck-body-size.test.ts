// Body text set under its placeholder's size is a fault to answer, as an overflow is, on new decks: the save that sets
// it ends by naming it with both sizes and the fix, fewer words; body text set larger, and a text box's own size,
// which no placeholder gives, are not named.
import { rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const SLIDE = [
  '# slide · layout "Title and Content"',
  "title: Why the bakery moves",
  "content:",
  "  Two ovens share one narrow yard",
  "  The lease on the older unit ends next spring",
  "text box · x 1.00 y 6.40 w 6.00 h 0.40: A note set apart",
  "",
].join("\n");

/** The last lines of the save that sets `size` on the line `find` matches, after the slide's own save. */
async function sized(find: RegExp, size: number): Promise<string[]> {
  const file = written("Sizes.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), SLIDE);
  if ((await ao("save", file)).exit !== 0) throw new Error("the slide was not added");
  edit(file, 2, find, (l) =>
    l.replace(/( · x [\d.]+ y [\d.]+ w [\d.]+ h [\d.]+)/u, `$1 · text ${size} pt`),
  );
  const saved = await ao("save", file);
  const at = saved.text.indexOf("Faults new since ao open");
  return at < 0 ? [] : saved.text.slice(at).split("\n").slice(1);
}

const UNDER =
  /: text (\d+(?:\.\d+)?) pt, under the (\d+(?:\.\d+)?) pt of its placeholder's body: fewer words keep that size$/u;

describe("body text set under its placeholder's size", () => {
  it("is named among the faults the save leaves, with both sizes", async () => {
    const named = (await sized(/^\{[a-z0-9]+\} content · /u, 12)).flatMap((l) => {
      const m = UNDER.exec(l);
      return m === null ? [] : [{ set: Number(m[1]), body: Number(m[2]) }];
    });
    expect(named.map((n) => ({ set: n.set, under: n.body > n.set }))).toEqual([
      { set: 12, under: true },
    ]);
  });

  it("is not named when the size is larger, nor on a text box, which no placeholder sizes", async () => {
    const larger = await sized(/^\{[a-z0-9]+\} content · /u, 40);
    const box = await sized(/^\{[a-z0-9]+\} text box · /u, 9);
    expect({
      larger: larger.filter((l) => UNDER.test(l)),
      box: box.filter((l) => UNDER.test(l)),
    }).toEqual({
      larger: [],
      box: [],
    });
  });
});
