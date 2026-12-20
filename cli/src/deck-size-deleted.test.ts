// A piece line's size deleted alone, on a deck opened again after the save that set it, takes no size away: the save
// does not say the file holds what the line asks, it names the size the text keeps and the line to write, and that line
// written sets the size.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const TABLE = /^(\{[a-z0-9]+\} content · table 3 × 3 · .*? · table style "[^"]+")/mu;

/** Slide 2's file rewritten by `edit`, saved with `args`; the receipt and its exit. */
async function saved(
  file: string,
  edit: (text: string) => string,
  ...args: string[]
): Promise<{ exit: number; text: string }> {
  const path = slidePath(file, 2);
  writeFileSync(path, edit(readFileSync(path, "utf8")));
  return ao("save", file, ...args);
}

it("names the size a table keeps when its size is deleted alone, and takes the size then written", async () => {
  const file = written("Bisque duties.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const lines = [
    '# slide · layout "Title and Content"',
    "title: Bisque duties",
    "content: table",
    "  | duty | Thrower | Glazer |",
    "  | mix slip | R | I |",
    "  | dry ware | I | R |",
  ];
  writeFileSync(join(`${file}.ao`, "slides", "02.md"), `${lines.join("\n")}\n`);
  expect((await ao("save", file)).exit).toBe(0);
  const set = await saved(file, (t) => t.replace(TABLE, "$1 · text 14 pt"), "--close");
  expect(set.text).toMatch(/text set to 14 pt/u);
  await ao("open", file);
  const gone = await saved(file, (t) => t.replace(" · text 14 pt", ""));
  expect({
    exit: gone.exit,
    holds: gone.text.includes("already holds what each changed line asks"),
    stays: /not written: \{[a-z0-9]+\} stays text 14 pt: a deleted size sets none; write `text N pt` on its line/u.test(
      gone.text,
    ),
  }).toEqual({ exit: 1, holds: false, stays: true });
  const again = await saved(file, (t) => t.replace(TABLE, "$1 · text 18 pt"));
  expect({ exit: again.exit, set: /text set to 18 pt/u.test(again.text) }).toEqual({
    exit: 0,
    set: true,
  });
});
