// The guide of a deck somebody made names the command that makes a deck about something else in its look, by the deck's
// own name; the guide of a deck being started does not, and says how a new one starts instead.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { bridgeDeck } from "./testing/bridge-deck.ts";
import { removeCopies, written } from "./testing/files.ts";
import { freeFile } from "./testing/like-deck.ts";

afterEach(removeCopies);

const guide = (file: string): string => readFileSync(join(`${file}.ao`, "README.md"), "utf8");

it("names the command under the count of a made deck's slides, with the deck's name in it", async () => {
  const file = written("Bridge.pptx", bridgeDeck());
  await ao("open", file);
  const lines = guide(file).split("\n");
  const at = lines.findIndex((l) => l.startsWith("7 slides of "));
  expect(lines[at + 1]).toBe(
    '`ao new "<new>.pptx" --like "Bridge.pptx"` makes a deck about something else in this one\'s look: its kinds of slide and its cards, none of its words.',
  );
});

it("is not in the guide of a deck just started", async () => {
  const file = freeFile("Kelp.pptx");
  await ao("new", file);
  expect(guide(file)).not.toContain("--like");
  expect(guide(file)).toContain("a new deck does not repeat one form on every slide");
});
