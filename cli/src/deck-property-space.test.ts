// A space left at the end of a line of deck.md is no part of the value: `language: en-GB ` sets en-GB, and a title is
// its words.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

it("reads a language and a title without the space after them", async () => {
  const file = written("Orchard walk.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const path = join(`${file}.ao`, "deck.md");
  const typed = readFileSync(path, "utf8").replace(/^language: .*$/mu, "language:  en-GB ").replace(/^title: .*$/mu, "title: Orchard walk ");
  writeFileSync(path, typed);
  const saved = await ao("save", file);
  expect(saved.text).not.toContain("Not written");
  expect(saved.text).toContain('title set to "Orchard walk", language set to "en-GB"');
  const now = readFileSync(path, "utf8");
  expect(now).toMatch(/^language: en-GB$/mu);
  expect(now).toMatch(/^title: Orchard walk$/mu);
});
