// A ⚑ line a save reads only where it wrote it: one a new line typed above it leaves under another line puts nothing
// back and is named as not read, and one written by hand under a paragraph is named as not read with the line that
// sets its size.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A new deck whose slide 2 lists three things to bring, saved, and then, with `size`, set to that size; its path. */
async function notes(name: string, size: number | null): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/02.md"),
    [`# slide · layout "${layout}"`, "title: Pack for the hill", "content:", "  • Bring gloves", "  • Bring string", "  • Bring soup", ""].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  if (size === null) return file;
  edit(file, (t) => t.replace(/^(\{[a-z0-9]+\} content · x [\d.]+ y [\d.]+ w [\d.]+ h [\d.]+)/mu, `$1 · text ${size} pt`));
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

const edit = (file: string, f: (text: string) => string): void => {
  const path = slidePath(file, 2);
  const text = readFileSync(path, "utf8");
  const next = f(text);
  expect(next).not.toBe(text);
  writeFileSync(path, next);
};

it("puts nothing back for a ⚑ line a new line typed above it leaves under another, and says it is not read", async () => {
  const file = await notes("Pack for the hill.pptx", 16);
  expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/\} • Bring gloves\n {4}⚑ 16 pt; class /u);
  edit(file, (t) => t.replace("} • Bring gloves\n", "} • Bring gloves\n  • Bring tea\n"));
  const s = await ao("save", file);
  expect(s.text).toMatch(/: a line added after \{[a-z0-9]+\}: "Bring tea"$/mu);
  expect(s.text).not.toMatch(/put back/u);
  expect(s.text).toMatch(/not written: the ⚑ line at line 8 is not read under another line: it stays \{[a-z0-9]+\}'s, /u);
  const after = readFileSync(slidePath(file, 2), "utf8");
  expect(after).toMatch(/^\{[a-z0-9]+\} content · .* · text 16 pt · /mu);
  expect(after).toMatch(/\} • Bring gloves\n {4}⚑ 16 pt; class [^\n]*\n {2}\{[a-z0-9]+\} • Bring tea\n/u);
});

it("names a ⚑ line written by hand under a paragraph as not read, with the line that sets its size", async () => {
  const file = await notes("Pack for the hill by hand.pptx", null);
  edit(file, (t) => t.replace("} • Bring string\n", "} • Bring string\n    ⚑ 16 pt; class body.1 is 24 pt\n"));
  const s = await ao("save", file);
  const line = s.text.split("\n").find((l) => l.includes("⚑ line is what a save writes")) ?? "";
  expect(line).toMatch(
    /not written: a ⚑ line is what a save writes, and one written by hand is not read: write `text 16 pt` on \{[a-z0-9]+\}'s line to set that size$/u,
  );
});

it("writes every line of a save whose new line was typed above a ⚑ line, and leaves none unwritten", async () => {
  const file = await notes("Pack for the hill again.pptx", 16);
  edit(file, (t) => t.replace("} • Bring gloves\n", "} • Bring gloves\n  • Bring tea\n"));
  const s = await ao("save", file);
  expect({ exit: s.exit, first: s.text.split("\n")[0] }).toEqual({
    exit: 0,
    first: "Saved Pack for the hill again.pptx: 1 change written.",
  });
  expect(s.text).not.toMatch(/not written|Not written|put back/u);
  const after = readFileSync(slidePath(file, 2), "utf8");
  expect(after).toMatch(/\} • Bring gloves\n {4}⚑ 16 pt; class [^\n]*\n {2}\{[a-z0-9]+\} • Bring tea\n/u);
  expect(after).toMatch(/^\{[a-z0-9]+\} content · .* · text 16 pt · /mu);
});
