// deck.md holds seven lines a save reads and lines of ao's own. A changed line of ao's own is answered in words true
// of that line: the line on the text's languages is not called the slide list, and the answer says the line is back
// as ao writes it. A changed line of the slide list keeps its own answer.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A new deck, the first line of its deck.md that `find` matches rewritten by `to`, saved: the save and deck.md after. */
async function changed(
  name: string,
  find: RegExp,
  to: (line: string) => string,
): Promise<{ text: string; line: number; was: string; now: string }> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const path = join(`${file}.ao`, "deck.md");
  const lines = readFileSync(path, "utf8").split("\n");
  const k = lines.findIndex((l) => find.test(l));
  expect(k).toBeGreaterThanOrEqual(0);
  const was = lines[k] ?? "";
  lines[k] = to(was);
  writeFileSync(path, lines.join("\n"));
  const saved = await ao("save", file);
  return { text: saved.text, line: k + 1, was, now: readFileSync(path, "utf8").split("\n")[k] ?? "" };
}

it("answers a changed line on the text's languages as a line of ao's own, put back", async () => {
  const s = await changed("Plum crates.pptx", /^The text's languages:/u, (l) => `${l} and the notes of slide 1`);
  expect(s.text).toContain(
    `- deck.md line ${s.line}: not written: this line is ao's own and is back as ao writes it: a save reads only deck.md's slide size, title, author, language, footer, slide numbers and look lines`,
  );
  expect(s.text).not.toMatch(/slide list/u);
  expect(s.now).toBe(s.was);
});

it("answers a changed line of the slide list as the slide list", async () => {
  const s = await changed("Plum crates two.pptx", /^slides\/01-/u, (l) => l.replace("(no title)", "Crates"));
  expect(s.text).toMatch(new RegExp(`^- deck\\.md line ${s.line}: not written: deck\\.md's slide list is read only: `, "mu"));
  expect(s.now).toBe(s.was);
});

it("lists it apart from the lines that stay as they were written, which a setting ao does not read is", async () => {
  const STAY = "Not written, to fix and save again (a line you wrote stays as you wrote it; a line you deleted is back):";
  const BACK = "Not written and not kept, as a save reads none of these lines (the file is back as ao writes it there):";
  const own = await changed("Plum crates three.pptx", /^The text's languages:/u, (l) => `${l} and the notes of slide 1`);
  expect(own.text).toContain(`${BACK}\n- deck.md line ${own.line}: `);
  expect(own.text).not.toContain(STAY);
  const set = await changed("Plum crates four.pptx", /^slide numbers:/u, () => "slide numbers: here and there");
  expect(set.text).toContain(`${STAY}\n- deck.md line ${set.line}: `);
  expect(set.text).not.toContain(BACK);
  expect(set.now).toBe("slide numbers: here and there");
});
