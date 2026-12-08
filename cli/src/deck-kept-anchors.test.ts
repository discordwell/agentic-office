// A deck folder laid out from an anchor map kept outside it (kept-anchors.ts: an earlier open of the same bytes, or
// the same file before a close) holds that map itself. Kept maps live in the temp folder, where the store prunes them
// and a cleaner may remove them, so a save names the anchors the folder's files show once the kept one is gone.
import { rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { versionAt } from "@agentic-office/host/door";
import { ao, edit, reread } from "./testing/deck-folder.ts";
import { generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const TITLE = /^\{[a-z0-9]+\} title\b.*: /u;

/** A title's words changed and saved on the folder `laidOut` gives, once its deck's kept map is gone. */
async function savedWithoutKeptMap(
  laidOut: (bytes: Uint8Array) => Promise<string>,
): Promise<{ head: string | undefined; inFile: boolean }> {
  // briefing.3, which no other test opens: removing its kept map leaves every other test's alone.
  const file = await laidOut(generatedDeck("briefing.3"));
  rmSync(join(tmpdir(), "ao-anchors", `${versionAt(file)}.json`), { force: true });
  edit(file, 2, TITLE, (l) => `${l.split(": ")[0] ?? ""}: Words the agent wrote`);
  const save = await ao("save", file);
  return {
    head: save.text.split("\n")[0],
    inFile: (await reread(file, 2)).includes(": Words the agent wrote"),
  };
}

describe("a deck folder laid out from a kept anchor map saves once that map is gone", () => {
  it("on a file of the same bytes as one opened before", async () => {
    const saved = await savedWithoutKeptMap(async (bytes) => {
      await ao("open", written("Deck.pptx", bytes));
      const file = written("Deck.pptx", bytes);
      await ao("open", file);
      return file;
    });
    expect(saved).toEqual({ head: "Saved Deck.pptx: 1 change written.", inFile: true });
  });

  it("on a file closed and opened again", async () => {
    const saved = await savedWithoutKeptMap(async (bytes) => {
      const file = written("Deck.pptx", bytes);
      await ao("open", file);
      await ao("close", file);
      await ao("open", file);
      return file;
    });
    expect(saved).toEqual({ head: "Saved Deck.pptx: 1 change written.", inFile: true });
  });
});
