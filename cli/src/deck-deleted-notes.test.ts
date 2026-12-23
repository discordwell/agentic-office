// A save that deletes slides says by the numbers they had before whose notes went with them.
import { readdirSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

it("names the notes of the deleted slides by the slides' numbers before, where others are put in and deleted in the same save", async () => {
  const slides = ["Terns", "Plovers", "Skuas", "Dunlins", "Murres", "Gulls"].map((t) => ({ layout: "Title Only" as const, notes: [`Say what the ${t.toLowerCase()} do.`], pieces: [titleOf(t)] }));
  const file = written("Birds.pptx", smallDeck("Birds", slides));
  await ao("open", file);
  for (const n of [3, 5, 6]) rmSync(slidePath(file, n));
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), '# slide · layout "Title Only"\ntitle: Petrels\n');
  const { text } = await ao("save", file);
  const at = text.split("\n").findIndex((l) => l.startsWith("Taken off with what it deleted"));
  expect(text.split("\n").slice(at + 1, at + 4)).toEqual([3, 5, 6].map((n) => `- the notes of slide ${n}`));
  expect(readdirSync(join(`${file}.ao`, "slides")).filter((f) => f.endsWith(".md"))).toHaveLength(4);
});
