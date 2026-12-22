// A line added to a placeholder's body whose lines were all set to one text size takes that size, in the save that
// sets the size and in any later one: the body's line reads `text 16 pt`, and no line of it is drawn at the
// layout's larger size. A line added to a body left at its layout's size states no size of its own.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, rereadAsMade, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const STALLS = ["Seed stall", "Cider press", "Hay bales", "Rope walk", "Lamb pens"];

/** A new deck with a slide whose body lists the stalls, one paragraph each; the deck's path. */
async function fair(name: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  const items = STALLS.map((s) => `  • ${s} by the north gate`);
  writeFileSync(
    join(`${file}.ao`, "slides/02.md"),
    [`# slide · layout "${layout}"`, "title: Pellmoor fair", "content:", ...items, ""].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

const CONTENT = /^\{[a-z0-9]+\} content · .*$/mu;

/** Slide 2's file rewritten by `to`, then saved. */
async function saved(file: string, to: (text: string) => string): Promise<void> {
  const path = slidePath(file, 2);
  writeFileSync(path, to(readFileSync(path, "utf8")));
  expect((await ao("save", file)).exit).toBe(0);
}

const sized = (text: string): string => text.replace(CONTENT, (l) => `${l} · text 16 pt`);
/** The text with a new list line of `words` under `stall`'s line and any ⚑ line that is its own. */
const lineAfter =
  (stall: string, words: string) =>
  (text: string): string => {
    const all = text.split("\n");
    let k = all.findIndex((l) => l.endsWith(`• ${stall} by the north gate`)) + 1;
    while (/^\s+⚑/u.test(all[k] ?? "")) k++;
    all.splice(k, 0, `  • ${words}`);
    return all.join("\n");
  };

/** Each list line of the file as a viewer of a fresh copy is told it: its words, and the size ⚑ under it if any. */
async function lines(file: string): Promise<{ words: string; flag: string }[]> {
  const all = (await rereadAsMade(file, 2)).split("\n");
  return all.flatMap((l, k) =>
    /•/u.test(l)
      ? [{ words: l.replace(/^.*• /u, ""), flag: /⚑ \d+ pt where/u.exec(all[k + 1] ?? "")?.[0] ?? "" }]
      : [],
  );
}

it("gives a line added in the save that sets the body's size that size", async () => {
  const file = await fair("Fair one.pptx");
  await saved(file, (t) => lineAfter("Cider press", "Pie cart by the south gate")(sized(t)));
  const got = await lines(file);
  expect(got.map((x) => x.words)).toContain("Pie cart by the south gate");
  expect(got).toHaveLength(6);
  expect(got.filter((x) => x.flag !== "⚑ 16 pt where").map((x) => x.words)).toEqual([]);
});

it("gives a line added later to a body set to one size that size", async () => {
  const file = await fair("Fair two.pptx");
  await saved(file, sized);
  await saved(file, lineAfter("Hay bales", "Ale tent by the south gate"));
  const got = await lines(file);
  expect(got).toHaveLength(6);
  expect(got.filter((x) => x.flag !== "⚑ 16 pt where").map((x) => x.words)).toEqual([]);
});

it("leaves a line added to a body at its layout's size with no size of its own", async () => {
  const file = await fair("Fair three.pptx");
  await saved(file, lineAfter("Hay bales", "Ale tent by the south gate"));
  const got = await lines(file);
  expect(got).toHaveLength(6);
  expect(got.filter((x) => x.flag !== "").map((x) => x.words)).toEqual([]);
});
