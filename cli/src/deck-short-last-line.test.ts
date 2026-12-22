// A new slide's text wraps where it does: a bullet, a takeaway or a cell whose last line is a word or two is no fault, nor
// is a title of three lines that ends on one word. A title of two lines whose second is one word is offered a ↵.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

const flags = (file: string, n: number): string[] =>
  readFileSync(slidePath(file, n), "utf8").split("\n").filter((l) => l.includes("⚑"));

const words = (n: number): string => Array.from({ length: n }, (_, i) => ["kiln", "glaze", "cone", "shelf"][i % 4]).join(" ");

describe("a new deck whose texts end on short last lines", () => {
  it("flags no bullet and no takeaway for it, whatever its length", async () => {
    // One of these lengths ends on a word alone, whichever fonts measure them.
    const lists = [0, 1, 2].map((k) =>
      [
        '# slide · layout "Content and Takeaway"',
        "title: What the kiln room needs",
        "content:",
        ...[18, 21, 24, 27].map((n) => `  • ${words(n + k)}`),
        `takeaway: ${words(20 + k)}`,
      ].join("\n"),
    );
    const { file, saved } = await newDeck(...lists);
    expect({
      flags: [2, 3, 4].flatMap((n) => flags(file, n)).filter((l) => /last line|takes \d lines/u.test(l)),
      said: /last line/u.test(saved),
    }).toEqual({ flags: [], said: false });
  });

  it("offers the ↵ for a title of two lines and asks for none", async () => {
    const { file, saved } = await newDeck('# slide · layout "Title Only"\ntitle: The kiln room needs a new door and four new shelves by midwinter');
    const head = readFileSync(slidePath(file, 2), "utf8").split("\n").find((l) => l.includes(" title · ")) ?? "";
    const word = / · a ↵ before "([^"]+)" would even its two lines$/u.exec(head)?.[1];
    expect({
      word,
      flags: flags(file, 2).filter((l) => l.includes("title")),
      offered: saved.includes(`title: a ↵ before "${word ?? ""}" would even its two lines`),
      last: saved.trimEnd().split("\n").at(-1),
    }).toEqual({ word: "and", flags: [], offered: true, last: "No fault new since ao open is left in the file." });
  });
});
