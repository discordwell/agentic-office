// A save is whole or nothing, and undo puts the file back: a save that stops on an error after it wrote leaves the
// file's bytes and its folder as they were before it, and one undo after a save that took two passes (a copied slide
// with a line added) gives back the bytes from before the save.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { withStore } from "./cli.ts";
import { deckSave } from "./deck/verbs.ts";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const TITLE = /^\{[a-z0-9]+\} title · .*: /u;
const NO_RENDERER = { PATH: "" };

describe("a save that stops on an error after it wrote", () => {
  it("leaves the file's bytes as they were, and the folder with the edit still to save", async () => {
    const file = written("Plan.pptx", generatedDeck("briefing.12"));
    const was = readFileSync(file);
    await ao("open", file);
    edit(file, 3, TITLE, (l) => `${l} for the spring`);
    const mine = readFileSync(slidePath(file, 3), "utf8");
    const stopped = withStore(
      "save",
      file,
      async () => {
        await deckSave(file, null, NO_RENDERER);
        throw new Error("a fault after the write");
      },
      {},
    );
    await expect(stopped).rejects.toThrow(/put back as they were before the save/u);
    const same = Buffer.compare(was, readFileSync(file));
    const folder = readFileSync(slidePath(file, 3), "utf8") === mine;
    const again = await ao("save", file);
    expect({
      same,
      folder,
      again: again.exit,
      written: !readFileSync(file).equals(was),
    }).toEqual({ same: 0, folder: true, again: 0, written: true });
  });
});

describe("undo after a save that copied a slide with a line added", () => {
  it("gives back the bytes from before the save, both passes taken back", async () => {
    const file = written("Plan.pptx", generatedDeck("briefing.12"));
    const was = readFileSync(file);
    await ao("open", file);
    const two = readFileSync(slidePath(file, 2), "utf8");
    const box = "text box · x 1.00 y 6.00 w 4.00 h 0.50: Only on the copy";
    const copy = /^notes \{/mu.test(two)
      ? two.replace(/^notes \{/mu, `${box}\nnotes {`)
      : `${two.trimEnd()}\n${box}\n`;
    writeFileSync(join(`${file}.ao`, "slides/02a.md"), copy);
    const saved = await ao("save", file);
    const undo = await ao("undo", file);
    expect({
      passes: saved.text.includes("Then the copied slides' added and deleted lines:"),
      undo: undo.exit,
      same: Buffer.compare(was, readFileSync(file)),
    }).toEqual({ passes: true, undo: 0, same: 0 });
  });
});
