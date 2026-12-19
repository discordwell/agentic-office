// A table cell left empty when its table was made, then filled by one save, takes a later save's edit of its words as
// a cell filled when the table was made does, in a session opened afresh as well as in the same one.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A deck whose second slide holds a table of counts, its two number columns empty. */
async function deck(): Promise<string> {
  const file = written("Ferry board.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [
      `# slide · layout "${layout}"`,
      "title: Jetty vote",
      "content:",
      "  | | Ayes | Noes |",
      "  | Slipway |  |  |",
      "  | Jetty |  |  |",
      "",
    ].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

/** Slide 2's file with the row of `label` given these words in its two empty cells. */
function filled(file: string, label: string, words: readonly [string, string]): void {
  const path = slidePath(file, 2);
  const row = new RegExp(`^( {2}\\| \\{\\w+\\} ${label} \\| \\{\\w+\\}) +\\| (\\{\\w+\\}) +\\|$`, "mu");
  const text = readFileSync(path, "utf8");
  expect(text).toMatch(row);
  writeFileSync(path, text.replace(row, `$1 ${words[0]} | $2 ${words[1]} |`));
}

/** Slide 2's file with the cell that reads `from` reading `to`. */
function changed(file: string, from: string, to: string): void {
  const path = slidePath(file, 2);
  const text = readFileSync(path, "utf8");
  expect(text).toContain(`} ${from} |`);
  writeFileSync(path, text.replace(`} ${from} |`, `} ${to} |`));
}

it("writes an edit of a cell an earlier save filled, in a session opened afresh", async () => {
  const file = await deck();
  filled(file, "Slipway", ["41", "9"]);
  filled(file, "Jetty", ["130", "57"]);
  expect((await ao("save", file, "--close")).exit).toBe(0);
  expect((await ao("open", file)).exit).toBe(0);
  changed(file, "57", "61");
  const s = await ao("save", file);
  expect(s.text).not.toMatch(/not written/iu);
  expect(s.exit).toBe(0);
  expect(await reread(file, 2)).toMatch(/^ {2}\| \{\w+\} Jetty \| \{\w+\} 130 \| \{\w+\} 61 \|$/mu);
});

it("writes an edit of a cell an earlier save filled, in the same session", async () => {
  const file = await deck();
  filled(file, "Slipway", ["41", "9"]);
  expect((await ao("save", file)).exit).toBe(0);
  changed(file, "9", "12");
  const s = await ao("save", file);
  expect(s.text).not.toMatch(/not written/iu);
  expect(await reread(file, 2)).toMatch(/^ {2}\| \{\w+\} Slipway \| \{\w+\} 41 \| \{\w+\} 12 \|$/mu);
});
