// What a save that writes speaker notes says of all the deck's: how many words they are, and how long they take aloud,
// as deck.md's second line does; nothing where the save leaves every slide's notes as they were.
import type { DeckBase } from "@agentic-office/deck/folder";

type Files = Pick<DeckBase, "slides" | "files">;

/** Every slide's notes as its file holds them, without the anchors, which a save may give anew. */
const notesIn = (x: Files): string =>
  x.slides
    .map((s) => /^notes(?: \{\w+\})?:[\s\S]*/mu.exec(x.files[s.file] ?? "")?.[0].replace(/\{\w+\}/gu, "").trim() ?? "")
    .filter((t) => t !== "notes :" && t !== "notes:" && t !== "")
    .join("\n");

export function notesTold(base: Files, now: Files): string[] {
  if (notesIn(base) === notesIn(now)) return [];
  const said = / · (notes on .+)$/mu.exec(now.files["deck.md"] ?? "")?.[1];
  return said === undefined ? [] : [`The deck now has ${said}.`];
}
