// A slide's file copied with words changed on its lines and nothing else: the save copies the slide with the new words
// and says no more, though the new slide's file shows the copied title in another form than the original's (its
// words on the title's line, not on a paragraph's line under it), so the two files do not match anchor for anchor. A
// line the copy adds is written too, since its pieces still match one for one; where they do not, as with its note
// emptied in the same save, the receipt still says that line is not written.
import { readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NOT_WRITTEN = "the lines added or deleted on it were not written";

/** A deck whose slide 2 holds a title, three bullets and a note, and the copy of slide 2's file `edit` makes. */
async function copiedWith(edit: (text: string) => string): Promise<{ file: string; exit: number; text: string }> {
  const file = written("Kilnyard.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const content = /^- "([^"]+)": title, content · [^·]* · one idea/mu.exec(theme)?.[1] ?? "";
  const slides = join(`${file}.ao`, "slides");
  writeFileSync(
    join(slides, "01a.md"),
    [
      `# slide · layout "${content}"`,
      "title: kiln loads",
      "content:",
      "  bisque ware",
      "  glaze ware",
      "  raku pieces",
      "notes:",
      "  name the cone first.",
      "",
    ].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  writeFileSync(join(slides, "02a.md"), edit(readFileSync(slidePath(file, 2), "utf8")));
  return { file, ...(await ao("save", file)) };
}

it("copies a slide with one word changed and says nothing of lines it did not write", async () => {
  const { file, exit, text } = await copiedWith((t) => t.replace("raku pieces", "raku tiles"));
  const files = readdirSync(join(`${file}.ao`, "slides")).sort();
  expect({
    exit,
    copied: /^- slides\/02a\.md line 1: slide \{[a-z0-9]+\} copied, with "raku pieces" → "raku tiles"$/mu.test(text),
    said: text.includes(NOT_WRITTEN),
    files: files.length,
    copy: readFileSync(slidePath(file, 3), "utf8").includes("• raku tiles"),
    original: readFileSync(slidePath(file, 2), "utf8").includes("• raku pieces"),
  }).toEqual({ exit: 0, copied: true, said: false, files: 3, copy: true, original: true });
});

const boxAdded = (t: string): string =>
  t.replace("raku pieces", "raku tiles").replace(/^(notes \{)/mu, "text box · x 0.60 y 5.40 w 6.00 h 0.80: saggar stack\n$1");

it("writes a text box line a copy adds where the line says, and keeps the slide's number", async () => {
  const { file, exit, text } = await copiedWith(boxAdded);
  expect({ exit, said: text.includes(NOT_WRITTEN) }).toEqual({ exit: 0, said: false });
  const copy = readFileSync(slidePath(file, 3), "utf8");
  expect(copy).toMatch(/^\{[a-z0-9]+\} text box · x 0\.60 y 5\.40 w 6\.00 h 0\.80 · .*: saggar stack$/mu);
  expect(copy).toMatch(/^\{[a-z0-9]+\} slide number · /mu);
  expect(readFileSync(slidePath(file, 2), "utf8")).not.toContain("saggar stack");
});

it("still names the line a copy adds that its save does not write", async () => {
  const { file, text } = await copiedWith((t) => boxAdded(t).replace("name the cone first.", ""));
  expect(text).toMatch(new RegExp(`^- slides/02a\\.md: the slide was copied .*${NOT_WRITTEN}`, "mu"));
  expect(readFileSync(slidePath(file, 3), "utf8")).not.toContain("saggar stack");
});
