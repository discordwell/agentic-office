// The folder's ⚑ lines are ao's own, and cost whoever edits it nothing: one typed, copied, reworded, moved or left at
// the left edge or under another line, in a slide's file, a new slide's, master.md, theme.md or deck.md, is passed over
// with nothing said, and the save's other changes are written. Only a ⚑ line that is deleted puts its piece back, and
// one a new line typed above it leaves under another piece is not deleted.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A deck with a list on slide 2, a text box, a table and notes on slide 3, saved; then the list set to 16 pt. */
async function hill(): Promise<string> {
  const file = written("Hill.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const slides = join(`${file}.ao`, "slides");
  writeFileSync(join(slides, "02.md"), '# slide · layout "Title and Content"\ntitle: Pack for the hill\ncontent:\n  • Bring gloves\n  • Bring string\n  • Bring soup\n');
  writeFileSync(
    join(slides, "03.md"),
    '# slide · layout "Title Only"\ntitle: Ferns by the wall\ntext box · x 1.00 y 2.00 w 6.00 h 0.60: Moss\ntable · x 1.00 y 3.00 w 6.00 h 1.20\n  | Fern | Height |\n  | Hart | 0.4 m |\n  | Male | 1.1 m |\nnotes: Say where the wall is.\n',
  );
  expect((await ao("save", file)).exit).toBe(0);
  edit(file, 2, (t) => t.replace(/^(\{\w+\} content · x [\d.]+ y [\d.]+ w [\d.]+ h [\d.]+)/mu, "$1 · text 16 pt"));
  expect((await ao("save", file)).exit).toBe(0);
  expect(readFileSync(slidePath(file, 2), "utf8")).toContain("(delete this line to put it back)");
  return file;
}

const edit = (file: string, n: number | string, f: (text: string) => string): void => {
  const path = typeof n === "number" ? slidePath(file, n) : join(`${file}.ao`, n);
  const text = readFileSync(path, "utf8");
  expect(f(text)).not.toBe(text);
  writeFileSync(path, f(text));
};

const FLAG = "⚑ seen, and left as it is";
/** `lines` put under the first line `find` matches. */
const under = (find: RegExp, ...lines: string[]) => (text: string): string => {
  const all = text.split("\n");
  const at = all.findIndex((l) => find.test(l));
  expect(at).toBeGreaterThanOrEqual(0);
  return [...all.slice(0, at + 1), ...lines, ...all.slice(at + 1)].join("\n");
};
const eachFlag = (f: (l: string) => string) => (text: string): string =>
  text.split("\n").map((l) => (/^\s*⚑/u.test(l) ? f(l) : l)).join("\n");

const PLACES: readonly (readonly [string, number | string, (text: string) => string])[] = [
  ["under a slide's first line", 3, under(/^# /u, `  ${FLAG}`)],
  ["at the left edge under a slide's first line", 3, under(/^# /u, FLAG)],
  ["at the left edge among a list's lines", 2, under(/Bring gloves/u, FLAG)],
  ["at the level of a list's lines", 2, under(/Bring soup/u, `  ${FLAG}`)],
  ["under a text box", 3, under(/ text box · /u, `  ${FLAG}`)],
  ["among a table's rows", 3, under(/\bHart\b/u, `  ${FLAG}`)],
  ["at the left edge among a table's rows", 3, under(/\bHart\b/u, FLAG)],
  ["under the notes", 3, under(/^notes/u, `  ${FLAG}`)],
  ["after the last line", 3, (t) => `${t.trimEnd()}\n${FLAG}\n`],
  ["in the place of the folder's own", 2, eachFlag((l) => l.replace(/⚑.*/u, "⚑ so on purpose"))],
  ["at the left edge, the folder's own", 2, eachFlag((l) => l.trimStart())],
  ["in master.md", "master.md", (t) => `${t.trimEnd()}\n${FLAG}\n`],
  ["in theme.md", "theme.md", (t) => `${t.trimEnd()}\n${FLAG}\n`],
  ["in deck.md", "deck.md", (t) => `${t.trimEnd()}\n${FLAG}\n`],
];

const silent = (text: string): void => {
  expect(text).not.toMatch(/not written|not read|Not saved|read only|put back/iu);
};

describe("a ⚑ line typed or changed", () => {
  it.each(PLACES)("%s costs a save nothing", async (_, n, to) => {
    const file = await hill();
    edit(file, n, to);
    edit(file, 3, (t) => t.replace(": Moss", ": Moss and lichen"));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(s.text).toMatch(/^Saved Hill\.pptx: 1 change written\./u);
    silent(s.text);
    const now = [2, 3].map((k) => readFileSync(slidePath(file, k), "utf8")).join("\n");
    expect(now).toContain(": Moss and lichen");
    expect(now).toMatch(/\} content · .* · text 16 pt/u);
    expect(now).not.toMatch(/seen, and left|on purpose/u);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("alone asks nothing, and is laid out anew", async () => {
    const file = await hill();
    edit(file, 2, eachFlag((l) => l.replace(/⚑.*/u, "⚑ so on purpose")));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    silent(s.text);
    expect(readFileSync(slidePath(file, 2), "utf8")).not.toContain("on purpose");
  });

  it("in a new slide's file is no line of it", async () => {
    const file = await hill();
    const lines = ['# slide · layout "Title and Content"', `  ${FLAG}`, "title: Rope", FLAG, "content:", "  • Bring rope", `    ${FLAG}`, "  • Bring tape", ""];
    writeFileSync(join(`${file}.ao`, "slides", "02b.md"), lines.join("\n"));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    silent(s.text);
    expect(readFileSync(slidePath(file, 3), "utf8")).toMatch(/• Bring rope\n(?: {4}⚑[^\n]*\n)*.*• Bring tape/u);
  });
});

describe("a ⚑ line that offers to put its piece back", () => {
  it("puts nothing back where a new piece's line is typed above it", async () => {
    const file = await hill();
    edit(file, 2, under(/Bring soup/u, "text box · x 8.00 y 6.00 w 3.00 h 0.60: Tea"));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(s.text).toMatch(/^Saved Hill\.pptx: 1 change written\./u);
    expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/\} content · .* · text 16 pt/u);
  });

  it("puts nothing back where every ⚑ line stands under the slide's first", async () => {
    const file = await hill();
    edit(file, 2, (t) => {
      const [head = "", ...rest] = t.split("\n");
      const own = (l: string): boolean => /^\s*⚑/u.test(l);
      return [head, ...rest.filter(own).map((l) => `  ${l.trimStart()}`), ...rest.filter((l) => !own(l))].join("\n");
    });
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/\} content · .* · text 16 pt/u);
  });

  it("puts nothing back where every ⚑ line stands at the end of the file, under the notes", async () => {
    const file = await hill();
    const own = (l: string): boolean => /^\s*⚑/u.test(l);
    edit(file, 2, (t) => {
      const lines = t.trimEnd().split("\n");
      return [...lines.filter((l) => !own(l)), ...lines.filter(own).map((l) => `  ${l.trimStart()}`), ""].join("\n");
    });
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/\} content · .* · text 16 pt/u);
  });

  it("puts the piece back where it is deleted, as before", async () => {
    const file = await hill();
    edit(file, 2, (t) => t.split("\n").filter((l) => !/^\s*⚑/u.test(l)).join("\n"));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(s.text).toMatch(/put back to its look and place/u);
    expect(readFileSync(slidePath(file, 2), "utf8")).not.toMatch(/text 16 pt/u);
  });
});
