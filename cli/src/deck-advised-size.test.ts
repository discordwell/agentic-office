// The size a ⚑ tells to write, so that a body's words or a table's rows stay inside, is no fault once written: the save
// that takes it names none, nor does any later one. A size under the one it told is as any other: a look unlike the
// deck's others, and a body under its placeholder's size.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, beforeEach, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const rows = Array.from({ length: 12 }, (_, i) => `  | Wherry ${i + 1} of the upper staithe | Reed | 4,200 | 8.33% |`);
const points = Array.from(
  { length: 9 },
  (_, i) => `  • Point ${i + 1}: the staithe is dredged before the wherries come back in the spring, and paid for by all`,
);
/** A slide of a table of the first `n` rows. */
const table = (n: number): string[] => [
  '# slide · layout "Title and Content"',
  `title: Bundles by wherry, ${n}`,
  "content:",
  "  | Wherry | Kind | Bundles | Share |",
  ...rows.slice(0, n),
];
const BODY = ['# slide · layout "Title and Content"', "title: What the reed cutters asked for", "content:", ...points];
const CONTENT = /^\{[a-z0-9]+\} content · /u;

const slide = (file: string, n: number): string => readFileSync(slidePath(file, n), "utf8");
/** The size slide n's ⚑ tells to add to its content's line. */
const told = (file: string, n: number): number => Number(/⚑ .*: add `· text (\d+) pt`/u.exec(slide(file, n))?.[1]);
const flags = (file: string, n: number): string[] => slide(file, n).split("\n").filter((l) => l.includes("⚑"));
const setTo = (file: string, n: number, pt: number): void => {
  edit(file, n, CONTENT, (l) => (/ · text \d+ pt/u.test(l) ? l.replace(/ · text \d+ pt/u, ` · text ${pt} pt`) : `${l.replace(/:$/u, "")} · text ${pt} pt`));
};
const NO_FAULT = "No fault new since ao open is left in the file.";

let file = "";
beforeEach(async () => {
  file = written("Wherries.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  // The deck's other two tables are at its tables' own size.
  for (const [name, lines] of [["01a", table(12)], ["01b", BODY], ["01c", table(2)], ["01d", table(3)]] as const)
    writeFileSync(join(`${file}.ao`, "slides", `${name}.md`), `${lines.join("\n")}\n`);
  if ((await ao("save", file)).exit !== 0) throw new Error("the slides were not added");
});

it("is no fault and no ⚑ on a table and on a body, in the save that takes it and in the next", async () => {
  const [rowsAt, bodyAt] = [told(file, 2), told(file, 3)];
  setTo(file, 2, rowsAt);
  setTo(file, 3, bodyAt);
  const taken = await ao("save", file);
  expect({ exit: taken.exit, table: flags(file, 2), body: flags(file, 3), last: taken.text.split("\n").at(-1) }).toEqual({
    exit: 0,
    table: [],
    body: [],
    last: NO_FAULT,
  });
  expect(slide(file, 2)).toMatch(new RegExp(`content · table .* · text ${rowsAt} pt`, "u"));
  expect(slide(file, 3)).toMatch(
    new RegExp(`content · .* · text ${bodyAt} pt · ${bodyAt} pt under its placeholder's \\d+ pt, which keeps its words in their box`, "u"),
  );
  edit(file, 3, /Point 2: the/u, (l) => l.replace("Point 2: the", "Point 2: that the"));
  const later = await ao("save", file);
  expect({ body: flags(file, 3), last: later.text.split("\n").at(-1) }).toEqual({ body: [], last: NO_FAULT });
});

it("leaves a size under the one it told flagged, and named among the faults of a body", async () => {
  const [rowsAt, bodyAt] = [told(file, 2) - 2, told(file, 3) - 2];
  setTo(file, 2, rowsAt);
  setTo(file, 3, bodyAt);
  const saved = await ao("save", file);
  expect(flags(file, 2)).toContainEqual(expect.stringMatching(new RegExp(`⚑ ${rowsAt} pt where the deck's `, "u")));
  expect(flags(file, 3)).toHaveLength(points.length);
  expect(saved.text).toMatch(new RegExp(`: text ${bodyAt} pt, under the \\d+ pt of its placeholder's body`, "u"));
});
