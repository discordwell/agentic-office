// A new table's cell, or a new row's, takes the alignment its [ ] writes, as an old cell does: [centered] or
// [right-aligned] before its words is its paragraph's alignment once saved, over the alignment ao gives a column of
// figures or the row it copies, and the line reads back with it.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

/** Each cell's alignment in the file's first table, row by row: its first paragraph's w:jc, or "" for none. */
const aligns = (file: string): string[][] =>
  [...(/<w:tbl>[\s\S]*?<\/w:tbl>/u.exec(mainXml(file))?.[0] ?? "").matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/gu)].map((r) =>
    [...r[0].matchAll(/<w:tc>[\s\S]*?<\/w:tc>/gu)].map((c) => /<w:jc w:val="(\w+)"\/>/u.exec(c[0])?.[1] ?? ""),
  );

/** The table's row lines, their anchors and the header row's fill, which ao gives a new table, left out. */
const rows = (file: string): string[] =>
  bodyLines(file)
    .filter((l) => /^\{[0-9a-z]{6}\} \| /u.test(l))
    .map((l) => l.slice(9).replace(/\[shaded D9D9D9\] /gu, "").replace(/shaded D9D9D9 · /gu, ""));

describe("a new cell's own alignment", () => {
  it("holds in a new table and in a new row, over a column of figures and the row copied", async () => {
    const file = written("Orchard rows.docx", new Uint8Array());
    rmSync(file);
    expect((await runAo(["new", file], {})).exit).toBe(0);
    editBody(file, (lines) => [
      `${lines[0]} The trees by the wall.`,
      "[header row] ⟦table⟧",
      "| **Tree** | [centered] **Crop** | **Note** |",
      "| Plums | [centered] 12 | [right-aligned] early |",
      "| Quinces | 7 | [centered] late |",
      ...lines.slice(1),
    ]);
    const made = await runAo(["save", file], {});
    expect(made.text).not.toMatch(/Not saved|Not written/u);
    expect(aligns(file)).toEqual([
      ["", "center", ""],
      ["", "center", "right"],
      ["", "right", "center"],
    ]);
    expect(rows(file)).toEqual([
      "| **Tree** | [centered] **Crop** | **Note** |",
      "| Plums | [centered] 12 | [right-aligned] early |",
      "| Quinces | [right-aligned] 7 | [centered] late |",
    ]);
    editBody(file, (lines) =>
      lines.flatMap((l) => (l.includes("| Quinces |") ? [l, "| [centered] Medlars | [centered] 3 | [right-aligned] late |"] : [l])),
    );
    const added = await runAo(["save", file], {});
    expect(added.text).not.toMatch(/Not saved|Not written/u);
    expect(aligns(file)[3]).toEqual(["center", "center", "right"]);
    expect(rows(file).at(-1)).toBe("| [centered] Medlars | [centered] 3 | [right-aligned] late |");
  });
});
