// The record of the documents a Claude Code session has open, which its Stop hook looks for before it starts ao: ao open
// adds a file, ao close takes it out, and the record goes with the last one.
import { existsSync, mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeAll, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

let dir = "";
beforeAll(() => {
  dir = mkdtempSync(join(tmpdir(), "ao-session-record-"));
  return () => rmSync(dir, { recursive: true, force: true });
});
afterEach(removeCopies);

it("goes once the last of the session's documents is closed", async () => {
  const env = { PATH: "", CLAUDE_CODE_SESSION_ID: "quay", AO_DATA: join(dir, "data") };
  const deck = smallDeck("Quay", [{ layout: "Title Only", pieces: [titleOf("The quay in winter")] }]);
  const files = [written("First.pptx", deck), written("Second.pptx", deck)];
  for (const file of files) await runAo(["open", file], env);
  const there: boolean[] = [];
  for (const file of files) {
    await runAo(["close", file], env);
    there.push(existsSync(join(dir, "data/sessions/quay.txt")));
  }
  expect(there).toEqual([true, false]);
});
