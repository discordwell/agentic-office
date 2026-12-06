// A new piece among others, on generated decks: a text box beside a content placeholder that holds a chart is
// written, since that placeholder is full; a new line among a group's members with a box of its own is a copy of the
// member above it at that box, nothing else moved, judged on the boxes the same save writes.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck, rowGroupOn } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

describe("a text box beside a placeholder that holds a chart", () => {
  it("is written", async () => {
    // briefing.12's slide 6 is Two Content: bullets on the left, a chart in the right placeholder.
    const file = written("Deck.pptx", generatedDeck("briefing.12"));
    await ao("open", file);
    expect(readFileSync(slidePath(file, 6), "utf8")).toMatch(/^\{[a-z0-9]+\} right · chart/mu);
    pieceAdded(file, 6, "text box · x 7.00 y 6.20 w 4.00 h 0.40: Figures held back");
    const saved = await ao("save", file);
    expect({
      exit: saved.exit,
      written: /text box · .*: Figures held back$/mu.test(await reread(file, 6)),
    }).toEqual({ exit: 0, written: true });
  });
});

/** The group's members as the file holds them: kind, box and words. */
const members = (text: string): string[] =>
  text.split("\n").flatMap((l) => {
    const m =
      /^ {2}\{[a-z0-9]+\} (rectangle)\b.*? · (x [\d.]+ y [\d.]+ w [\d.]+ h [\d.]+).*?(: .*)?$/u.exec(
        l,
      );
    return m === null ? [] : [`${m[1]} · ${m[2]}${m[3] ?? ""}`];
  });

// rowGroupOn: a group of "One", "Two" and "Three", 1.50 × 0.50 in at x 1.00, 3.25 and 5.50, y 6.00; the group's box
// is x 1.00 to 7.00.
describe("a new line among a group's members with a box of its own", () => {
  it("is a copy of the member above it at that box, and no other member moves", async () => {
    const file = written("Deck.pptx", rowGroupOn(generatedDeck("briefing.6"), 2));
    await ao("open", file);
    edit(file, 2, /: One$/u, (l) => `${l}\n  rectangle · x 2.60 y 6.00 w 0.50 h 0.50: Four`);
    const saved = await ao("save", file);
    expect({ exit: saved.exit, members: members(await reread(file, 2)) }).toEqual({
      exit: 0,
      members: [
        "rectangle · x 1.00 y 6.00 w 1.50 h 0.50: One",
        "rectangle · x 2.60 y 6.00 w 0.50 h 0.50: Four",
        "rectangle · x 3.25 y 6.00 w 1.50 h 0.50: Two",
        "rectangle · x 5.50 y 6.00 w 1.50 h 0.50: Three",
      ],
    });
  });

  it("lands at a box a member left in the same save, as written", async () => {
    const file = written("Deck.pptx", rowGroupOn(generatedDeck("briefing.6"), 2));
    await ao("open", file);
    // Three moves left, and a new line takes the box it had.
    edit(file, 2, /: Three$/u, (l) =>
      l.replace(" x 5.50 ", " x 4.90 ").replace(/ w 1\.50 /u, " w 0.50 "),
    );
    edit(file, 2, /: Three$/u, (l) => `${l}\n  rectangle · x 5.50 y 6.00 w 1.50 h 0.50: Five`);
    const saved = await ao("save", file);
    expect({ exit: saved.exit, members: members(await reread(file, 2)) }).toEqual({
      exit: 0,
      members: [
        "rectangle · x 1.00 y 6.00 w 1.50 h 0.50: One",
        "rectangle · x 3.25 y 6.00 w 1.50 h 0.50: Two",
        "rectangle · x 4.90 y 6.00 w 0.50 h 0.50: Three",
        "rectangle · x 5.50 y 6.00 w 1.50 h 0.50: Five",
      ],
    });
  });
});
