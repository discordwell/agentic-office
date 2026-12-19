// A deck save whose receipt says "Not saved" leaves the file's bytes as they were. Where the engine wrote a line
// that the file read back after the save does not hold, and no line the save sent is held, the file is put back:
// no undo record is left for that save, and the line waits in the folder as written. A save that wrote a copied
// slide and then none of the lines added on the copy does not say "Not saved" of them.
import { readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const SLIDE = [
  '# slide · layout "Title and Content"',
  "title: What the rope shed needs",
  "content:",
  "  Tar and hemp",
  "  A longer bench",
  "",
].join("\n");

async function shed(name: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), SLIDE);
  if ((await ao("save", file)).exit !== 0) throw new Error("the slide was not added");
  return file;
}

const slides = (file: string): number => readdirSync(join(`${file}.ao`, "slides")).length;

/** The save, the file's bytes after it against before, slide 2's file, and what an undo then takes back. */
async function savedOnce(file: string): Promise<Record<string, unknown>> {
  const was = readFileSync(file);
  const saved = await ao("save", file);
  const same = readFileSync(file).equals(was);
  const kept = readFileSync(slidePath(file, 2), "utf8");
  const undo = await ao("undo", file);
  return {
    head: saved.text.split("\n")[0],
    same,
    kept,
    undo: undo.text.split("\n")[0],
    // The undo takes back the save before this one, which added slide 2.
    slides: slides(file),
  };
}

it("puts the file back where the one line it wrote is not what the file then holds", async () => {
  const file = await shed("Ropes.pptx");
  // A title at 1 pt is drawn as text under 4 pt, so its line can never read back as written.
  edit(file, 2, /\} title · .* · fits$/u, (l) => l.replace(" · fits", " · text 1 pt"));
  expect(await savedOnce(file)).toEqual({
    head: "Not saved: no line of the folder was written to Ropes.pptx by this save; it keeps what the folder's earlier save wrote.",
    same: true,
    kept: expect.stringMatching(/\} title · [^\n]* · text 1 pt\n/u),
    undo: expect.stringMatching(/^Undone: /u),
    slides: 1,
  });
});

it("puts the file back where the marks it wrote beside a refused line are not what the file holds", async () => {
  const file = await shed("Ropes two.pptx");
  // The title's style is bold, so bold on one of its words prints nowhere on the line the file gives.
  edit(file, 2, /\} What the rope shed needs$/u, (l) => l.replace("rope shed", "**rope** shed"));
  // Marks on part of a word are refused.
  edit(file, 2, /• A longer bench$/u, (l) => l.replace("longer", "long**er**"));
  expect(await savedOnce(file)).toEqual({
    head: "Not saved: no line of the folder was written to Ropes two.pptx by this save; it keeps what the folder's earlier save wrote.",
    same: true,
    kept: expect.stringContaining("• A long**er** bench\n"),
    undo: expect.stringMatching(/^Undone: /u),
    slides: 1,
  });
});

it("says of a copy's added lines that none was written, not that the save saved nothing", async () => {
  const file = written("Plan.pptx", generatedDeck("briefing.12"));
  await ao("open", file);
  const was = readFileSync(file);
  const two = readFileSync(slidePath(file, 2), "utf8");
  // A picture of no file beside the deck, with no alt text, is refused.
  const picture = "picture · x 1.00 y 2.00 w 3.00 h 2.00: harbour.png";
  const copy = /^notes \{/mu.test(two)
    ? two.replace(/^notes \{/mu, `${picture}\nnotes {`)
    : `${two.trimEnd()}\n${picture}\n`;
  writeFileSync(join(`${file}.ao`, "slides/02a.md"), copy);
  const saved = await ao("save", file);
  expect({
    copied: saved.text.startsWith("Saved Plan.pptx: 1 change written."),
    then: saved.text.includes(
      "Then the copied slides' added and deleted lines:\nNone of them was written to Plan.pptx.\n",
    ),
    notSaved: saved.text.includes("Not saved"),
    same: readFileSync(file).equals(was),
  }).toEqual({ copied: true, then: true, notSaved: false, same: false });
});
