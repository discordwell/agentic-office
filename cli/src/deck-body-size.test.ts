// Body text set under its placeholder's size is a fault to answer, as an overflow is, on new decks: the save that sets
// it ends by naming it with both sizes and the fix (deleting the size where its words fit at its placeholder's, else
// its last paragraphs on another slide where that keeps its size); body text set larger, and a text box's own size, which no placeholder gives, are not named. A size the slide's own placeholder sets in its list style is that
// placeholder's body, not a size set by hand: a slide copied with it is not named, and text set by hand under it is.
import { copyFileSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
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

/** A save's last lines: the faults new since ao open, or none. */
const lastLines = (text: string): string[] => {
  const at = text.indexOf("Faults new since ao open");
  return at < 0 ? [] : text.slice(at).split("\n").slice(1);
};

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
  return lastLines((await ao("save", file)).text);
}

/**
 * A new deck whose second slide's body placeholder sets 20 pt in its own list style, opened afresh; then that slide
 * copied as a new slide by its file, and saved: the copy's save, and the deck.
 */
async function ownList(): Promise<{
  readonly copied: { exit: number; text: string };
  readonly file: string;
}> {
  const made = written("Body style.pptx", new Uint8Array());
  rmSync(made);
  await ao("new", made);
  writeFileSync(join(`${made}.ao`, "slides/01a.md"), SLIDE);
  if ((await ao("save", made)).exit !== 0) throw new Error("the slide was not added");
  const own = '<a:lstStyle><a:lvl1pPr><a:defRPr sz="2000"/></a:lvl1pPr></a:lstStyle>';
  const bytes = partsRewritten(
    new Uint8Array(readFileSync(made)),
    (d) => (d.slides[1] === undefined ? [] : [d.slides[1].part]),
    (xml) => {
      const at = xml.indexOf('idx="1"');
      const end = xml.indexOf("</p:sp>", at);
      if (at < 0 || end < 0) throw new Error("the slide has no body placeholder");
      const sp = xml.slice(at, end);
      const next = sp.includes("<a:lstStyle/>")
        ? sp.replace("<a:lstStyle/>", own)
        : sp.replace(/(<a:bodyPr\b[^>]*\/>|<\/a:bodyPr>)/u, `$1${own}`);
      return xml.slice(0, at) + next + xml.slice(end);
    },
  );
  const file = written("Body style again.pptx", bytes);
  if ((await ao("open", file)).exit !== 0) throw new Error("the deck does not open");
  copyFileSync(slidePath(file, 2), join(`${file}.ao`, "slides", "02a.md"));
  return { copied: await ao("save", file), file };
}

const UNDER =
  /: text (\d+(?:\.\d+)?) pt, under the (\d+(?:\.\d+)?) pt of its placeholder's body(?:: (?:its last (?:\d+ paragraphs|paragraph) on another slide,? |a larger box, or part of its words on another slide, )keeps? that size|, at which its words fit: delete `text \1 pt` from its line)$/u;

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

  it("is not named on a slide whose placeholder sets its body's size in its own list style, and is named under it", async () => {
    const { copied, file } = await ownList();
    edit(file, 3, /^\{[a-z0-9]+\} content · /u, (l) =>
      l.replace(/( · x [\d.]+ y [\d.]+ w [\d.]+ h [\d.]+)/u, "$1 · text 16 pt"),
    );
    const set = lastLines((await ao("save", file)).text).flatMap((l) => {
      const m = UNDER.exec(l);
      return m === null ? [] : [{ set: Number(m[1]), body: Number(m[2]) }];
    });
    expect({
      copied: copied.exit,
      named: lastLines(copied.text).filter((l) => UNDER.test(l)),
      set,
    }).toEqual({ copied: 0, named: [], set: [{ set: 16, body: 20 }] });
  });
});
