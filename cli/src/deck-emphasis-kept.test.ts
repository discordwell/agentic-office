// A look put back keeps the words' emphasis, on a new deck: body text whose size is set by hand shows a ⚑ line under
// each paragraph, and deleting those lines puts the placeholder's own size back while bold and italic paragraphs stay
// bold and italic, as their marks in the folder show them. Emphasis is the words' own, so no ⚑ line names it.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const SLIDE = [
  '# slide · layout "Title and Content"',
  "title: Two ways to book a hall",
  "content:",
  "  **Old way: a list on the door**",
  "  Bookings clash on busy evenings",
  "  *Source: the caretaker's diary, autumn*",
  "",
].join("\n");

describe("a look put back", () => {
  it("keeps bold and italic paragraphs bold and italic while their size goes back to the placeholder's", async () => {
    const file = written("Emphasis.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), SLIDE);
    if ((await ao("save", file)).exit !== 0) throw new Error("the slide was not added");
    edit(file, 2, /^\{[a-z0-9]+\} content · /u, (l) =>
      l.replace(/( · x [\d.]+ y [\d.]+ w [\d.]+ h [\d.]+)/u, "$1 · text 14 pt"),
    );
    const set = await ao("save", file);
    const path = slidePath(file, 2);
    const flagged = readFileSync(path, "utf8");
    const backs = (t: string): string[] =>
      t
        .split("\n")
        .filter((l) => l.trim().startsWith("⚑") && l.endsWith("(delete this line to put it back)"));
    writeFileSync(
      path,
      flagged
        .split("\n")
        .filter((l) => !backs(l).length)
        .join("\n"),
    );
    const back = await ao("save", file);
    const now = await reread(file, 2);
    expect({
      set: set.exit,
      flagged: backs(flagged).length > 0,
      named: backs(flagged).filter((l) => /\b(?:bold|italic)\b/u.test(l)),
      back: back.exit,
      bold: now.includes("**Old way: a list on the door**"),
      italic: now.includes("*Source: the caretaker's diary, autumn*"),
      size: backs(now),
    }).toEqual({ set: 0, flagged: true, named: [], back: 0, bold: true, italic: true, size: [] });
  });
});
