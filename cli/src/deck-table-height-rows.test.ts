// A table's line whose h a save asks is the height its rows take after that save, as a row the same save adds makes
// it, is written whole: the receipt lists no part of it as not written, and the save ends clean.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const TABLE = /^(\{[a-z0-9]+\} table \d+ × 3 · x 0\.92) y ([\d.]+) w 8\.00 h ([\d.]+)/mu;

/** A new deck with a slide of a four-row table, saved; its file. */
async function tally(name: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const lines = [
    '# slide · layout "Title Only"',
    "title: Newt tally",
    "table · x 0.92 y 2.95 w 8.00 h 2.00",
    "  |  | Ditch | Moat |",
    "  | Ospery | 4 | 2 |",
    "  | Tarnwick | 7 | 1 |",
    "  | Wexcombe | 3 | 5 |",
  ];
  writeFileSync(join(`${file}.ao`, "slides", "02.md"), `${lines.join("\n")}\n`);
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

/** Slide 2's file with a row added under the Tarnwick row and its table line rewritten by `line`. */
function withRow(file: string, line: (head: string) => string): void {
  const path = slidePath(file, 2);
  const text = readFileSync(path, "utf8")
    .replace(/^( {2}\| \{[a-z0-9]+\} Tarnwick \|.*\n)/mu, "$1  | Spawn | 1 | 0 |\n")
    .replace(TABLE, (_m, head: string) => line(head));
  writeFileSync(path, text);
}

it("writes a table's line whose h is the height its rows take with the row the same save adds", async () => {
  // The height five rows take, from a save that adds the row alone.
  const probe = await tally("Newt probe.pptx");
  const four = TABLE.exec(readFileSync(slidePath(probe, 2), "utf8"));
  withRow(probe, () => four?.[0] ?? "");
  expect((await ao("save", probe)).exit).toBe(0);
  const five = TABLE.exec(readFileSync(slidePath(probe, 2), "utf8"))?.[3] ?? "";
  expect(Number(five)).toBeGreaterThan(Number(four?.[3]));

  const file = await tally("Newt tally.pptx");
  withRow(file, (head) => `${head} y 2.85 w 8.00 h ${five}`);
  const saved = await ao("save", file);
  const line = TABLE.exec(readFileSync(slidePath(file, 2), "utf8"));
  expect({
    exit: saved.exit,
    head: saved.text.split("\n")[0],
    notWritten: /not written/iu.test(saved.text),
    place: [line?.[2], line?.[3]],
  }).toEqual({
    exit: 0,
    head: "Saved Newt tally.pptx: 2 changes written.",
    notWritten: false,
    place: ["2.85", five],
  });
});
