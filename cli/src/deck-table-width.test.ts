// A table's w changed on its line: its columns' widths scaled to the new width, the receipt naming the widths it set;
// a w its line's new widths do not add up to is named with the widths to write; and a line two refusals name alike is
// listed once.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const TABLE = / content · table 4 × 4 · /u;
const lineOf = (file: string): string =>
  readFileSync(slidePath(file, 4), "utf8")
    .split("\n")
    .find((l) => TABLE.test(l)) ?? "";
const notWritten = (text: string): string[] =>
  text.split("\n").filter((l) => /^- slides\/\S+ line \d+: .*not written/iu.test(l));

it("scales a table's columns to a new w on its line", async () => {
  // The table is 11.50 in wide in four columns of 2.88 in (2.875 drawn).
  const file = written("Bean rows.pptx", generatedDeck("briefing.6"));
  await ao("open", file);
  edit(file, 4, TABLE, (l) => l.replace(" w 11.50 ", " w 10.00 "));
  const save = await ao("save", file);
  const line = lineOf(file);
  expect({
    exit: save.exit,
    said: save.text.includes("columns set to 2.50, 2.50, 2.50, 2.50 in"),
    notWritten: notWritten(save.text),
    w: / w 10\.00 /u.test(line),
    widths: line.includes(" · widths 2.50, 2.50, 2.50, 2.50 in"),
  }).toEqual({ exit: 0, said: true, notWritten: [], w: true, widths: true });
});

it("names a new w its line's new widths do not make, with the widths that would", async () => {
  const file = written("Bean beds.pptx", generatedDeck("briefing.6"));
  await ao("open", file);
  const widths = " · widths 3.00, 3.00, 3.00, 1.00 in";
  edit(file, 4, TABLE, (l) =>
    l.replace(" w 11.50 ", " w 8.00 ").replace(/ · widths [\d., ]+ in/u, widths),
  );
  const save = await ao("save", file);
  const refused = notWritten(save.text);
  expect({
    said: save.text.includes("columns set to 3.00, 3.00, 3.00, 1.00 in"),
    refused: refused.length,
    names: refused[0]?.includes("`widths 2.40, 2.40, 2.40, 0.80 in`"),
  }).toEqual({ said: true, refused: 1, names: true });
});

it("lists a line once where its cells' fill and text colour are both refused alike", async () => {
  const file = written("Bean tints.pptx", generatedDeck("briefing.6"));
  await ao("open", file);
  const cell = /\| \{([a-z0-9]+)\} Transit /u.exec(readFileSync(slidePath(file, 4), "utf8"))?.[1];
  const colours = ` · cell fills {${cell}} 7A5BA6 · cell text {${cell}} FFFF00`;
  edit(file, 4, TABLE, (l) => l.replace(/ · widths [\d., ]+ in/u, (w) => `${w}${colours}`));
  await ao("save", file);
  edit(file, 4, TABLE, (l) => l.replace(colours, ""));
  const save = await ao("save", file);
  expect({
    head: save.text.split("\n")[0],
    refused: notWritten(save.text).length,
  }).toEqual({
    head: "Not saved: no line of the folder was written to Bean tints.pptx by this save; it keeps what the folder's earlier save wrote.",
    refused: 1,
  });
});
