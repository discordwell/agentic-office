// A card's words and a pieces block's title written with the folder's sign for a no-break space, `stat: 12⍽kg` as the
// guide writes a number and its unit, are saved with a no-break space, as every other line's are, not the sign itself.
import { rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

it("saves a card's ⍽ as a no-break space", async () => {
  const file = written("Crates.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(
    join(`${file}.ao`, "slides", "02.md"),
    [
      '# slide · layout "Title and Content"',
      "title: Crate weights",
      "content: pieces · row · title Crates of 12⍽kg",
      "- stat: 12⍽kg",
      "  text: Pears in each crate, about 9⍽kg net",
      "",
    ].join("\n"),
  );
  if ((await ao("save", file)).exit !== 0) throw new Error("the card was not added");
  const now = await reread(file, 2);
  expect({
    stat: /12⍽kg/u.test(now),
    text: now.includes("about 9⍽kg net"),
    title: now.includes("Crates of 12⍽kg"),
    sign: now.includes("\\⍽"),
  }).toEqual({ stat: true, text: true, title: true, sign: false });
});
