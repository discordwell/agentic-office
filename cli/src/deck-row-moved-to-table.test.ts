// A table row's line cut from one slide's table and pasted, anchors and all, among another slide's table rows moves
// the row there: the table it joins holds its words where the line went, and the table it left no longer does. Where
// the row cannot join that table, the save writes neither half, so the row stays in the table it was in.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** The name of the layout whose placeholders are `places`, by theme.md. */
function layoutWith(file: string, places: string): string {
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  return new RegExp(`^- "([^"]+)": ${places} · `, "mu").exec(theme)?.[1] ?? "";
}

/** A deck whose slides 2 and 3 each hold a table, of `rows2` and `rows3`. */
async function twoTables(rows2: readonly string[], rows3: readonly string[]): Promise<string> {
  const file = written("Skiffs.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const layout = layoutWith(file, "title, content");
  for (const [name, title, rows] of [
    ["01a.md", "Skiff chores one", rows2],
    ["01b.md", "Skiff chores two", rows3],
  ] as const)
    writeFileSync(
      join(`${file}.ao`, "slides", name),
      [`# slide · layout "${layout}"`, `title: ${title}`, "content:", "  table"]
        .concat(rows.map((r) => `  ${r}`), "")
        .join("\n"),
    );
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

/** Slide 2's row line holding `words` cut from its file and put after the last row line of slide 3's. */
function rowMoved(file: string, words: string): void {
  const [from, to] = [slidePath(file, 2), slidePath(file, 3)];
  const a = readFileSync(from, "utf8").split("\n");
  const row = a.find((l) => l.includes(`} ${words} |`)) ?? "";
  writeFileSync(from, a.filter((l) => l !== row).join("\n"));
  const b = readFileSync(to, "utf8").split("\n");
  const last = b.findLastIndex((l) => /^ {2}\| \{/u.test(l));
  writeFileSync(to, [...b.slice(0, last + 1), row, ...b.slice(last + 1)].join("\n"));
}

/** Each row of a slide's file, its cells' words without their anchors. */
const rowsOf = (text: string): string[] =>
  text
    .split("\n")
    .filter((l) => /^ {2}\| /u.test(l))
    .map((l) => l.replace(/\{[a-z0-9]+\} /gu, "").trim());

describe("a table row's line moved to another slide's table", () => {
  it("moves the row into the table it joins, where its line went", async () => {
    const file = await twoTables(
      ["| Chore | Dues |", "| Tar the skiff | Brun |", "| Coil the warp | Mirel |"],
      ["| Chore | Dues |", "| Scrape the skiff | Quarn |", "| Bilge the hold | Ostrel |"],
    );
    rowMoved(file, "Coil the warp");
    const s = await ao("save", file);
    expect(s.text).not.toMatch(/Not written/u);
    expect(rowsOf(await reread(file, 2))).toEqual(["| Chore | Dues |", "| Tar the skiff | Brun |"]);
    expect(rowsOf(await reread(file, 3))).toEqual([
      "| Chore | Dues |",
      "| Scrape the skiff | Quarn |",
      "| Bilge the hold | Ostrel |",
      "| Coil the warp | Mirel |",
    ]);
    expect(s.exit).toBe(0);
  });

  it("keeps the row where it was when the table it was put in cannot take it", async () => {
    // Slide 3's table has three columns: a row of two cells is no row of it.
    const file = await twoTables(
      ["| Chore | Dues |", "| Tar the skiff | Brun |", "| Coil the warp | Mirel |"],
      ["| Chore | Dues | Tally |", "| Scrape the skiff | Quarn | 4 |"],
    );
    rowMoved(file, "Coil the warp");
    const s = await ao("save", file);
    expect(s.text).toMatch(/Not written/u);
    expect(s.text).not.toMatch(/^- .* row deleted: "Coil the warp \| Mirel"$/mu);
    expect(rowsOf(await reread(file, 2))).toEqual([
      "| Chore | Dues |",
      "| Tar the skiff | Brun |",
      "| Coil the warp | Mirel |",
    ]);
    expect(rowsOf(await reread(file, 3))).toEqual([
      "| Chore | Dues | Tally |",
      "| Scrape the skiff | Quarn | 4 |",
    ]);
    // The moved line stays in the folder as written, so the next save names it again.
    expect(readFileSync(slidePath(file, 3), "utf8")).toMatch(
      /\| \{[a-z0-9]+\} Coil the warp \| \{[a-z0-9]+\} Mirel \|/u,
    );
    expect(s.exit).toBe(1);
  });
});
