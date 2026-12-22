// A takeaway drawn up under a short table goes back to its layout's place once the table is deleted, so that cards
// written in the table's place have the room and the width the layout gives them.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

const box = (text: string, label: string): number[] =>
  (new RegExp(`^\\{\\w+\\} ${label}(?: .*?)? · x ([\\d.]+) y ([\\d.]+) w ([\\d.]+) h`, "mu").exec(text) ?? []).slice(1).map(Number);

it("a takeaway goes back to its place when the table over it is replaced by cards", async () => {
  const { file } = await newDeck(
    [
      '# slide · layout "Content and Takeaway"',
      "title: The west kiln fits",
      "content:",
      "  | We need | West |",
      "  | 60 pots a day | 70 |",
      "  | Two hands | One |",
      "takeaway: It does more with fewer.",
    ].join("\n"),
  );
  const path = slidePath(file, 2);
  const before = readFileSync(path, "utf8");
  const lines = before.split("\n");
  const from = lines.findIndex((l) => /^\{\w+\} content · table/u.test(l));
  let to = from + 1;
  while (lines[to]?.startsWith("  ") === true) to++;
  lines.splice(from, to - from, "pieces · row", "  - heading: 60 pots a day", "    text: It makes 70", "  - heading: Two hands", "    text: One does it");
  writeFileSync(path, lines.join("\n"));
  const saved = await ao("save", file);
  const after = readFileSync(slidePath(file, 2), "utf8");
  const [x, , w] = box(after, 'group "Pieces"');
  expect({ exit: saved.exit, was: (box(before, "takeaway")[1] ?? 9) < 5, now: box(after, "takeaway"), cards: [x, w] }).toEqual({
    exit: 0,
    was: true,
    now: [0.6, 5.65, 12.13],
    cards: [0.6, 12.13],
  });
});
