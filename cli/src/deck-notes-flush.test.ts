// Speaker-notes lines written at the left edge under a slide's `notes {id}:`, on a slide the deck has, are the notes, as
// they are in a new slide's file, and the receipt says so: every line there but one that is a piece's or the slide's own
// number, date or footer, which is that.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { ao, notesOf, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const SAID = ["Nibbled hazel shells mean a dormouse.", "Hush for the last stretch.", "Dormouse nests sit low"];
const BOX = "text box · x 1.00 y 6.40 w 6.00 h 0.50: Hazel walk";

/** A new deck with `lines` written after its first slide's notes line. */
async function withNotesLines(lines: readonly string[]): Promise<{ file: string }> {
  const file = written("Dormouse walk.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const path = slidePath(file, 1);
  const text = readFileSync(path, "utf8");
  if (!/^notes \{[a-z0-9]+\}:$/mu.test(text)) throw new Error("the slide's file has no notes line");
  writeFileSync(path, `${text.trimEnd()}\n${lines.join("\n")}\n`);
  return { file };
}

/** The notes' paragraphs as slide 1's file shows them after the save. */
const notesIn = async (file: string): Promise<string[]> =>
  notesOf(await reread(file, 1)).trim().split("\n").slice(1).map((l) => l.replace(/^ {2}\{[a-z0-9]+\} /u, ""));

describe("speaker notes at the left edge under a slide's notes line", () => {
  it("are the notes, and say so; a piece's line after them is a piece", async () => {
    const { file } = await withNotesLines([...SAID, BOX]);
    const saved = await ao("save", file);
    expect(saved.text).toContain('a text box added: "Hazel walk"');
    expect(saved.text).toMatch(
      /^- slides\/\S+ line \d+: the lines typed at the left edge under this notes line are read as the notes$/mu,
    );
    expect(await notesIn(file)).toEqual(SAID);
  });

  it("are the notes whatever their words start with and however deep each is", async () => {
    const lines = [
      "Ask: who has seen a nest?",
      "- Pause for the shells",
      "table of what we saw goes round now",
      "  Then the last stretch",
      "Hush at the gate",
    ];
    const { file } = await withNotesLines(lines);
    const saved = await ao("save", file);
    expect({ exit: saved.exit, notes: await notesIn(file) }).toEqual({
      exit: 0,
      notes: [
        "Ask: who has seen a nest?",
        "Pause for the shells",
        "table of what we saw goes round now",
        "Then the last stretch",
        "Hush at the gate",
      ],
    });
  });

  it("keep the paragraphs the notes had, their lines moved to the left edge too", async () => {
    const { file } = await withNotesLines(SAID.map((x) => `  ${x}`));
    await ao("save", file);
    const path = slidePath(file, 1);
    const [head = "", notes = ""] = readFileSync(path, "utf8").split(/^(?=notes \{)/mu);
    writeFileSync(path, `${head}${notes.replace(/^ {2}/gmu, "").trimEnd()}\nHome by dark\n`);
    const saved = await ao("save", file);
    expect(saved.text).toMatch(/^Saved [^\n]*: 1 change written\.$/mu);
    expect({ exit: saved.exit, notes: await notesIn(file) }).toEqual({ exit: 0, notes: [...SAID, "Home by dark"] });
  });
});
