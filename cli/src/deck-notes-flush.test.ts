// Speaker-notes lines written at the left edge under a slide's `notes {id}:`, on a slide the deck has, are refused with
// what to write: two spaces before each, under that notes line. They are not read as the notes, since a line there may
// be a piece written in no form; a new slide's file takes such lines under its `notes:`.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { ao, notesOf, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const SAID = ["Nibbled hazel shells mean a dormouse.", "Hush for the last stretch.", "Dormouse nests sit low"];
const BOX = "text box · x 1.00 y 6.40 w 6.00 h 0.50: Hazel walk";

/** A new deck with `lines` written after its first slide's notes line; the deck and that line's anchor. */
async function withNotesLines(lines: readonly string[]): Promise<{ file: string; id: string }> {
  const file = written("Dormouse walk.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const path = slidePath(file, 1);
  const text = readFileSync(path, "utf8");
  const id = /^notes \{([a-z0-9]+)\}:$/mu.exec(text)?.[1];
  if (id === undefined) throw new Error("the slide's file has no notes line");
  writeFileSync(path, `${text.trimEnd()}\n${lines.join("\n")}\n`);
  return { file, id };
}

describe("speaker notes at the left edge under a slide's notes line", () => {
  it("are refused naming the notes and their two spaces; a piece's line after them is a piece", async () => {
    const { file, id } = await withNotesLines([...SAID, BOX]);
    const saved = await ao("save", file);
    expect(saved.text).toContain('a text box added: "Hazel walk"');
    for (const words of SAID) {
      const line = saved.text.split("\n").find((l) => l.includes(`"${words}"`)) ?? "";
      expect(line).toMatch(/not written/u);
      expect(line).toContain(
        `lines of a slide's notes take two spaces before them, under \`notes {${id}}:\``,
      );
    }
  });

  it("stay under the notes line as written, and are the notes once given the two spaces there", async () => {
    const { file } = await withNotesLines(SAID);
    await ao("save", file);
    const path = slidePath(file, 1);
    const kept = notesOf(readFileSync(path, "utf8"));
    for (const words of SAID) expect(kept).toContain(`\n${words}\n`);
    writeFileSync(path, readFileSync(path, "utf8").replace(/^(?=[A-Z])/gmu, "  "));
    const saved = await ao("save", file);
    expect(saved.text).not.toMatch(/not written/iu);
    const read = await reread(file, 1);
    expect(notesOf(read).trim().split("\n").slice(1)).toEqual(
      SAID.map((s) => expect.stringMatching(new RegExp(`^ {2}\\{[a-z0-9]+\\} ${s}$`, "u"))),
    );
    expect(read.slice(0, read.indexOf("\nnotes {"))).not.toContain(SAID[0]);
  });
});
