// A box whose words stand on its own line (`…: words`) and are written instead as lines under it: the first line under
// it takes the old words' place and the others follow, so the old words are gone and the receipt says what replaced
// them. Words taken off the line with no line under it to take them are named as kept, never kept without a word.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const BOX = /^(\{[a-z0-9]+\} text box · x 8\.00 y 2\.00 w 4\.00 h 1\.50)[^\n]*: \+38% since spring$/mu;

/** A new deck with a slide holding a box of one line of words, saved: the deck's path. */
async function boxed(name: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(
    join(`${file}.ao`, "slides", "02.md"),
    [
      '# slide · layout "Title Only"',
      "title: Damson yields",
      "text box · x 8.00 y 2.00 w 4.00 h 1.50 · text 24 pt: +38% since spring",
      "",
    ].join("\n"),
  );
  const save = await ao("save", file);
  if (save.exit !== 0 || !BOX.test(readFileSync(slidePath(file, 2), "utf8")))
    throw new Error(save.text);
  return file;
}

it("puts lines written under a box in place of the words its line held", async () => {
  const file = await boxed("Damson.pptx");
  const path = slidePath(file, 2);
  writeFileSync(
    path,
    readFileSync(path, "utf8").replace(
      BOX,
      "$1 · text 24 pt\n  Past yields do not promise future crates.\n  From the orchard ledger.",
    ),
  );
  const receipt = (await ao("save", file)).text;
  const now = await reread(file, 2);
  expect({
    old: now.includes("+38% since spring"),
    first: now.includes("Past yields do not promise future crates."),
    second: now.includes("From the orchard ledger."),
    said: receipt.includes('"+38% since spring"'),
  }).toEqual({ old: false, first: true, second: true, said: true });
});

it("names a box's words taken off its line with no line under it to take them as kept", async () => {
  const file = await boxed("Damson again.pptx");
  const path = slidePath(file, 2);
  writeFileSync(path, readFileSync(path, "utf8").replace(BOX, "$1 · text 24 pt"));
  const save = await ao("save", file);
  expect({
    exit: save.exit,
    named: /Not written[\s\S]*"\+38% since spring"/u.test(save.text),
    kept: (await reread(file, 2)).includes("+38% since spring"),
  }).toEqual({ exit: 1, named: true, kept: true });
});
