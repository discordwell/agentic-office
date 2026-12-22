// A line a save does not write stays in the folder as the agent wrote it, with every line under it: a placeholder's
// line with its words under it, and a run of new paragraph lines. A form written over the slide's own content goes in,
// in that one's place.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A deck whose slide 2, on the layout of a title and a content, holds `lines` under its title. */
async function slide(lines: readonly string[]): Promise<string> {
  const file = written("Wigeon.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [`# slide · layout "${layout}"`, "title: Eider count", ...lines, ""].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

/** Slide 2's file with `more` written before the line `before` matches, or its notes' line; `drop` lines left out. */
function edited(file: string, more: readonly string[], before = /^notes\b/u, drop = /^$^/u): string[] {
  const path = slidePath(file, 2);
  const lines = readFileSync(path, "utf8")
    .split("\n")
    .filter((l) => !drop.test(l));
  const at = lines.findIndex((l) => before.test(l));
  writeFileSync(path, [...lines.slice(0, at), ...more, ...lines.slice(at)].join("\n"));
  return [...more];
}

/** Whether slide 2's file holds `lines` in their order, one after another. */
function holds(file: string, lines: readonly string[]): boolean {
  return readFileSync(slidePath(file, 2), "utf8").includes(lines.join("\n"));
}

it.each([
  ["pieces · row", ["  - stat: 41", "    heading: Shag ledges", "  - stat: 12", "    heading: Brent geese"], /^\{[a-z0-9]+\} group "Pieces" · (x [^·\n]*)/mu],
  ["table", ["  | Ledge | Shags |", "  | Low | 41 |"], /^\{[a-z0-9]+\} (?:content · )?table 2 × 2 · (x [^·\n]*)/mu],
])("writes `content: %s` over the slide's content, where a new slide has it", async (form, under, built) => {
  const block = [`content: ${form}`, ...under];
  const file = await slide(["content:", "  Plover nests"]);
  const [head = ""] = readFileSync(slidePath(file, 2), "utf8").split("\n");
  writeFileSync(join(`${file}.ao`, "slides/09.md"), [`# slide · ${/layout "[^"]+"/u.exec(head)?.[0] ?? ""}`, "title: Eider count", ...block, ""].join("\n"));
  edited(file, block, /^\{[a-z0-9]+\} slide number · /u, /^\{[a-z0-9]+\} content · |^ {2}\{[a-z0-9]+\} • Plover nests$/u);
  const s = await ao("save", file);
  const [now, fresh] = [2, 3].map((n) => readFileSync(slidePath(file, n), "utf8"));
  expect(s.text).not.toContain("ot written");
  expect(s.exit).toBe(0);
  expect(now).not.toMatch(/Plover nests|\} content · x/u);
  expect(built.exec(now ?? "")?.[1]).toBeDefined();
  expect(built.exec(now ?? "")?.[1]).toBe(built.exec(fresh ?? "")?.[1]);
});

it("keeps the words under a placeholder's line a slide that holds that placeholder refuses", async () => {
  const file = await slide(["content:", "  Plover nests"]);
  const more = edited(file, ["content:", "  Shag ledges", "  Brent geese"]);
  const s = await ao("save", file);
  expect(s.text).toMatch(/not written: this slide holds its content already/u);
  expect(holds(file, more)).toBe(true);
  expect(s.exit).toBe(1);
});

it("keeps every line of a run of new lines it refuses", async () => {
  const file = await slide(["content:", "  Plover nests"]);
  const more = edited(file, ["  Shag on the <kbd>ledge</kbd>", "  Brent geese"], /^\{[a-z0-9]+\} slide number · /u);
  const s = await ao("save", file);
  expect(s.text).toMatch(/2 lines added .* Not written: /u);
  expect(holds(file, more)).toBe(true);
  expect(s.exit).toBe(1);
});
