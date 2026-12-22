// `content: pieces · row` builds a block of pieces in the slide's placeholder. A size or a colour typed on that line is
// none the block takes: the answer says so and where it is set, on a new slide and on one that stands.
import { readdirSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const BLOCK = ["content · text 14 pt · words tx1 on bg2: pieces · row", "- heading: Thwart", "  text: mended in May", "- heading: Rowlock", "  text: mended in June"];
const NOTE =
  "`text 14 pt`, `words tx1 on bg2` are not written: a pieces block takes no such fact; ao gives its pieces one look and one " +
  "size that fits their place, and each piece's own line takes another once it is saved";

async function made(slide: readonly string[]): Promise<{ readonly file: string; readonly exit: number; readonly text: string }> {
  const file = written("Bilge.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${slide.join("\n")}\n`);
  return { file, ...(await ao("save", file)) };
}

it("names a size and a colour typed on a pieces block's placeholder line of a new slide", async () => {
  const { file, exit, text } = await made(['# slide · layout "Title and Content"', "title: Bilge work", ...BLOCK]);
  expect({ exit, slides: readdirSync(join(`${file}.ao`, "slides")).length }).toEqual({ exit: 0, slides: 2 });
  expect(text).toContain(`Read otherwise than typed:\n- slides/01a.md line 3: ${NOTE}\n`);
  // The size goes on a piece's own line, as the note says.
  edit(file, 2, /rounded rectangle/u, (l) => l.replace(/ · text \S+ pt/u, " · text 16–16 pt"));
  expect((await ao("save", file)).exit).toBe(0);
  edit(file, 2, /rounded rectangle/u, (l) => {
    expect(l).toContain(" · text 16 pt");
    return l;
  });
});

it("names them on a slide that stands", async () => {
  const { file } = await made(['# slide · layout "Title and Content"', "title: Bilge work"]);
  pieceAdded(file, 2, BLOCK.join("\n"));
  const at = slidePath(file, 2);
  const { exit, text } = await ao("save", file);
  expect(exit, text).toBe(0);
  expect(text).toMatch(new RegExp(`- slides/${at.split("/").at(-1) ?? ""} line \\d+: `, "u"));
  expect(text).toContain(NOTE);
});
