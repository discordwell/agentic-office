// deck.md's `footer:` changed on a deck whose slides show one: each slide's own footer line shows the new words after
// the save, so the receipt does not name it among the words the save took out of the file.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { deckLineSet, footOf } from "./testing/foot.ts";
import { copied, removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const DECK = join(import.meta.dirname, "testing/libreoffice-masters.pptx");

it("names no slide's footer line as words lost once deck.md's footer changes them", async () => {
  const file = copied(DECK, "Slipway.pptx");
  await ao("open", file);
  deckLineSet(file, "footer", "Orvane slipway, autumn");
  const saved = await ao("save", file);
  expect({
    exit: saved.exit,
    lost: saved.text.split("\n").filter((l) => l.includes("Orvane slipway, spring")),
    shown: footOf(file).map((s) => s.footer),
    line: / footer · .*: Orvane slipway, autumn$/mu.test(readFileSync(slidePath(file, 2), "utf8")),
  }).toEqual({
    exit: 0,
    lost: [],
    shown: [null, "Orvane slipway, autumn", "Orvane slipway, autumn", null],
    line: true,
  });
});
