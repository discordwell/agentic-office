// A deck that holds no slide yet, as another program's empty one or a template: open names its layouts, and a save writes
// the slides its folder is given.
import { mkdirSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterAll, expect, test } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { smallDeck } from "./testing/small-deck.ts";

afterAll(removeCopies);

test("a deck of no slides lists its layouts, and its first save writes the slides", async () => {
  const bare = written("Bare.pptx", smallDeck("Bare", []));
  const opened = await ao("open", bare);
  expect(opened.text).toMatch(/- "Title and Content": title, content/u);
  mkdirSync(join(`${bare}.ao`, "slides"), { recursive: true });
  writeFileSync(join(`${bare}.ao`, "slides", "01.md"), '# slide · layout "Title Only"\ntitle: Tides\n');
  expect(await ao("save", bare)).toMatchObject({ exit: 0 });
  expect(savedDeck(bare).deck.slides).toHaveLength(1);
});
