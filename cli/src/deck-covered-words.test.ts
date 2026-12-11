// Words a piece drawn in front of them covers, on new decks: a save that moves a picture or a filled box over the
// start of a text box's words names the text box, the piece in front, where it covers them and what clears it (its
// line moved above, the box narrowed, or the piece moved), as a fault new with the save; a picture whose pixels over
// the words are see-through covers nothing, read alike from a plain PNG, an interlaced one and a GIF, and a picture
// whose pixels cannot be read is not named. The covers here are 0.03 in, under the 0.05 in an overlap ⚑ takes:
// PowerPoint sets a text box's words 0.10 in inside its left edge, and the piece in front ends 0.03 in past that.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { bandPng, framedSquarePng, interlacedStripPng, stripGif } from "./testing/png.ts";

afterEach(removeCopies);

const WORDS = "Lanterns stay lit until the ferry docks";

/**
 * A new deck whose second slide holds a text box at x 1.00 y 3.00 and, in front of it, the piece `front` drawn low on
 * the slide, clear of the words, given a fill of its own when `fill`; then the same piece moved up to y 2.90, its
 * right edge at x 1.13: the last save's receipt, and the anchors of the text box and the piece in front.
 */
async function moved(
  front: string,
  fill = false,
): Promise<{ text: string; box: string; over: string }> {
  const file = written("Covered.pptx", new Uint8Array());
  rmSync(file);
  writeFileSync(join(dirname(file), "solid.png"), framedSquarePng(40, 10, 29));
  writeFileSync(join(dirname(file), "clear.png"), bandPng(40, 40, 36, 40));
  // Dark on their left three quarters; the quarter over the words' start is see-through.
  writeFileSync(join(dirname(file), "strip.png"), interlacedStripPng(40, 30));
  writeFileSync(join(dirname(file), "strip.gif"), stripGif(40, 30));
  writeFileSync(join(dirname(file), "unread.gif"), stripGif(40, 30, 12));
  await ao("new", file);
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    `# slide · layout "Title Only"\ntitle: Evening\ntext box · x 1.00 y 3.00 w 6.00 h 0.60: ${WORDS}\n${front}\n`,
  );
  const first = await ao("save", file);
  if (first.exit !== 0) throw new Error(first.text);
  if (fill) {
    edit(file, 2, / y 5\.80 w 1\.13 h 1\.13/u, (l) =>
      l.replace(" · fits", " · fits · words FFFFFF on 1F4E79"),
    );
    const filled = await ao("save", file);
    if (filled.exit !== 0) throw new Error(filled.text);
  }
  edit(file, 2, / y 5\.80 w 1\.13 h 1\.13/u, (l) => l.replace(" y 5.80 ", " y 2.90 "));
  const second = await ao("save", file);
  const lines = readFileSync(slidePath(file, 2), "utf8").split("\n");
  const anchor = (find: RegExp): string =>
    /^\{([a-z0-9]+)\}/u.exec(lines.find((l) => find.test(l)) ?? "")?.[1] ?? "";
  return {
    text: second.text,
    box: anchor(new RegExp(WORDS, "u")),
    over: anchor(/ y 2\.90 w 1\.13 /u),
  };
}

/** The receipt's lines that name words under another piece. */
const under = (text: string): string[] => text.split("\n").filter((l) => / words under /u.test(l));

describe("words a piece drawn in front of them covers", () => {
  it("are named after the save that moved a picture over them, with the three ways to clear it", async () => {
    const r = await moved("picture · x 0.00 y 5.80 w 1.13 h 1.13: solid.png\n  alt: A square code");
    const named = under(r.text);
    const fault = `{${r.box}} text box: words under {${r.over}}, drawn in front of them at x 1.10`;
    expect({
      receipt: named.some((l) => l.includes(fault) && l.endsWith("(new with this save)")),
      last: named.some((l) => l.includes(fault) && !l.endsWith("(new with this save)")),
      behind: named.every((l) =>
        l.includes(`the line of {${r.over}} moved above this one draws it behind them`),
      ),
      narrow: named.every((l) => l.includes("narrowing this box 0.13 in from the left")),
      move: named.every((l) => l.includes(`moving {${r.over}} left 0.03 in clears it`)),
    }).toEqual({ receipt: true, last: true, behind: true, narrow: true, move: true });
  });

  it("are named under a filled box moved over them", async () => {
    const r = await moved("text box · x 0.00 y 5.80 w 1.13 h 1.13: Tide", true);
    expect(
      under(r.text).some((l) => l.includes(`{${r.box}} text box: words under {${r.over}}`)),
    ).toBe(true);
  });

  it("are not named under a picture whose pixels over them are see-through", async () => {
    const r = await moved(
      "picture · x 0.00 y 5.80 w 1.13 h 1.13: clear.png\n  alt: A band at the foot",
    );
    expect({ over: r.over !== "", named: under(r.text) }).toEqual({ over: true, named: [] });
  });

  it("are not named under the see-through part of an interlaced PNG or a GIF, nor under a picture ao cannot read", async () => {
    const named = async (picture: string): Promise<{ over: boolean; named: string[] }> => {
      const r = await moved(`picture · x 0.00 y 5.80 w 1.13 h 1.13: ${picture}\n  alt: A mark`);
      return { over: r.over !== "", named: under(r.text) };
    };
    const none = { over: true, named: [] };
    expect({
      interlaced: await named("strip.png"),
      gif: await named("strip.gif"),
      unread: await named("unread.gif"),
    }).toEqual({ interlaced: none, gif: none, unread: none });
  });
});
