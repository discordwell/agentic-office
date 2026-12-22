// A new slide's place is its file's name's: where its first line names another, the receipt says where it stands and
// the file name that puts it where the line says, and that name does; a number that agrees brings no words.
import { readFileSync, renameSync, writeFileSync } from "node:fs";
import { basename, dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

const head = (n: string, title: string): string => `# slide${n} · layout "Title Only"\ntitle: ${title}\n`;

/** A deck of a title slide, "Wash" and "Fill", and what a save says of `text` typed as slides/`name`. */
async function typed(name: string, text: string): Promise<{ file: string; said: string }> {
  const { file } = await newDeck(head("", "Wash"));
  writeFileSync(join(dirname(slidePath(file, 2)), "02a.md"), head("", "Fill"));
  expect((await ao("save", file)).exit).toBe(0);
  writeFileSync(join(dirname(slidePath(file, 2)), name), text);
  const save = await ao("save", file);
  expect(save.exit, save.text).toBe(0);
  return { file, said: save.text.split("\n").find((l) => l.includes("slide added from layout")) ?? "" };
}
const titleAt = (file: string, n: number): string => /\btitle · [^\n]*\n(?: {2}\{\w+\} )?(\w+)/u.exec(readFileSync(slidePath(file, n), "utf8"))?.[1] ?? "";

it("says where a slide stands that its first line puts past the deck's end", async () => {
  const { file, said } = await typed("02a.md", head(" 9", "Rinse"));
  expect(titleAt(file, 3)).toBe("Rinse");
  expect(said).toContain("; it is slide 3, as its file's name says, and not the 9 of its first line: the deck has 4 slides");
});

it("says the file name that puts it where its first line says, and that name does", async () => {
  const { file, said } = await typed("01a.md", head(" 4", "Rinse"));
  expect(titleAt(file, 2)).toBe("Rinse");
  const name = /it is slide 2, .* rename its file `slides\/([^`]+)` to put it at 4/u.exec(said)?.[1] ?? "";
  expect(name, said).not.toBe("");
  const path = slidePath(file, 2);
  renameSync(path, join(dirname(path), name));
  const save = await ao("save", file);
  expect(save.exit, save.text).toBe(0);
  expect([2, 3, 4].map((n) => titleAt(file, n))).toEqual(["Wash", "Fill", "Rinse"]);
  expect(basename(slidePath(file, 4))).toMatch(/^04-/u);
});

it.each(["", " 3", " 2"])("says nothing of a place for `slide%s` in 02a.md", async (n) => {
  const { file, said } = await typed("02a.md", head(n, "Rinse"));
  expect(titleAt(file, 3)).toBe("Rinse");
  expect(said).not.toContain("it is slide");
});
