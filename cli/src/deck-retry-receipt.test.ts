// A save that writes no line, after an earlier save of the same folder wrote some and refused others, says in its
// head that the file keeps what that earlier save wrote: "Not saved" alone reads as if the file held none of it.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const head = (text: string): string => text.split("\n")[0] ?? "";

/** A deck of a title slide and one slide of bullets, saved, closed and opened afresh. */
async function deck(): Promise<string> {
  const file = written("Rope walk.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [`# slide · layout "${layout}"`, "title: Rope walk shifts", "content:", "  Hemp in at six", ""].join(
      "\n",
    ),
  );
  expect((await ao("save", file, "--close")).exit).toBe(0);
  expect((await ao("open", file)).exit).toBe(0);
  return file;
}

it("says a save that wrote nothing leaves the file holding the folder's earlier save", async () => {
  const file = await deck();
  edit(file, 2, /\} Rope walk shifts$/u, (l) => l.replace("shifts", "shifts this week"));
  pieceAdded(file, 2, "content: grid 2 × 2 · x 1.00 y 4.00 w 6.00 h 1.00");
  const first = await ao("save", file);
  expect(head(first.text)).toBe("Saved Rope walk.pptx: 1 change written, 1 not.");
  const retry = await ao("save", file);
  expect(head(retry.text)).toBe(
    "Not saved: no line of the folder was written to Rope walk.pptx by this save; it keeps what the folder's earlier save wrote.",
  );
  expect(await reread(file, 2)).toMatch(/\} Rope walk shifts this week$/mu);
});

it("names no earlier save where the folder's saves since ao open wrote nothing", async () => {
  const file = await deck();
  pieceAdded(file, 2, "content: grid 2 × 2 · x 1.00 y 4.00 w 6.00 h 1.00");
  const first = await ao("save", file);
  expect(head(first.text)).toBe("Not saved: no line of the folder was written to Rope walk.pptx.");
  expect(head((await ao("save", file)).text)).toBe(
    "Not saved: no line of the folder was written to Rope walk.pptx.",
  );
});
