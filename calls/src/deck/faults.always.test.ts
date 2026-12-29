// What once harmed somebody's deck when it was changed, by what it was.
import { expect, test } from "vitest";
import { harbour } from "../testing/deck.ts";
import { changed, lineWith, textsOn } from "../testing/edits.ts";

test("a table's row written whole takes other words in its first cell, or in every cell", async () => {
  const file = harbour();
  const { line } = await lineWith(file, "| Gig |");
  for (const text of ["| Long gig | 120 | 124 |", "| Long gig | 130 | 134 |"]) {
    const done = await changed(file, [{ line, text }]);
    expect((await textsOn(done.file, 2)).filter((t) => t.startsWith("|"))).toEqual(["| Boat | 2026 | 2027 |", text, "| Yawl | 180 | 185 |"]);
  }
});
