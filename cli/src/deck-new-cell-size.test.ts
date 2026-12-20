// The cells a save adds to a table, a column's beside the row's cells and an empty row's under the column's, take the
// size the table's cells are set to, so a letter a later save types into an empty one draws at that size, not the
// deck's.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** Each cell of slide 2's table as the file holds it: its words and every size it states, by row. */
function cellsOf(file: string): { readonly words: string; readonly sizes: string[] }[][] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const read = partXml(opened.doc, "/ppt/slides/slide2.xml");
  const xml = read?.ok === true ? read.xml.text : "";
  return [...xml.matchAll(/<a:tr\b[\s\S]*?<\/a:tr>/gu)].map((r) =>
    [...r[0].matchAll(/<a:tc\b[\s\S]*?<\/a:tc>/gu)].map((c) => ({
      words: [...c[0].matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1]).join(""),
      sizes: [...c[0].matchAll(/ sz="(\d+)"/gu)].map((s) => s[1] ?? ""),
    })),
  );
}

/** Slide 2's file with `edit` applied to its lines, saved; the save's exit. */
async function saved(file: string, edit: (lines: string[]) => string[]): Promise<number> {
  const path = slidePath(file, 2);
  writeFileSync(path, edit(readFileSync(path, "utf8").split("\n")).join("\n"));
  return (await ao("save", file)).exit;
}

it("gives a save's new cells the table's size, which a letter typed into one later takes", async () => {
  const file = written("Bisque firing.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const lines = [
    '# slide · layout "Title and Content"',
    "title: Bisque firing",
    "content: table",
    "  | duty | Thrower | Fettler |",
    "  | mix slip | R | I |",
    "  | dry ware | I | R |",
  ];
  writeFileSync(join(`${file}.ao`, "slides", "02.md"), `${lines.join("\n")}\n`);
  expect((await ao("save", file)).exit).toBe(0);
  // The table set to 14 pt, then a column and an empty row added, then a letter typed into each new empty cell.
  expect(
    await saved(file, (ls) =>
      ls.map((l) => l.replace(/(table 3 × 3 · .*? · table style "[^"]+")/u, "$1 · text 14 pt")),
    ),
  ).toBe(0);
  expect(
    await saved(file, (ls) =>
      ls.flatMap((l) => {
        if (!l.startsWith("  | {")) return [l];
        const cell = l.includes("duty") ? " Glazer |" : "  |";
        const row = l.includes("dry ware") ? ["  | load shelves |  |  |  |"] : [];
        return [`${l}${cell}`, ...row];
      }),
    ),
  ).toBe(0);
  expect(
    await saved(file, (ls) =>
      ls.map((l) =>
        l.includes("mix slip")
          ? l.replace(/\{([a-z0-9]+)\}  \|$/u, "{$1} C |")
          : l.includes("load shelves")
            ? l.replace(/\| \{([a-z0-9]+)\}  \| \{/u, "| {$1} A | {")
            : l,
      ),
    ),
  ).toBe(0);
  const rows = cellsOf(file);
  const typed = rows.flat().filter((c) => c.words === "C" || c.words === "A");
  expect({
    typed: typed.map((c) => c.words).sort(),
    sizes: [...new Set(typed.flatMap((c) => c.sizes))],
    each: typed.every((c) => c.sizes.length > 0),
  }).toEqual({ typed: ["A", "C"], sizes: ["1400"], each: true });
});
