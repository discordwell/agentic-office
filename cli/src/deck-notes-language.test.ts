// Speaker notes typed under a slide's `notes {id}:` line on a deck whose language deck.md sets are marked in that
// language, as the slide's words are, so a reader's proofing and a screen reader take them in it.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml, pptxStarter } from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** The runs of slide 1's notes as the saved file holds them, each its a:rPr's lang or "none". */
function notesLangs(file: string): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error(opened.refusal.reason);
  const deck = readDeck(opened.doc);
  const part = deck.ok ? deck.model.slides[0]?.notes?.part : undefined;
  const read = part === undefined ? undefined : partXml(opened.doc, part);
  const xml = read?.ok === true ? read.xml.text : "";
  return [...xml.matchAll(/<a:r>(?:<a:rPr\b([^>]*)\/?>)?/gu)].map(
    (m) => /\slang="([^"]+)"/u.exec(m[1] ?? "")?.[1] ?? "none",
  );
}

it("marks new notes in the language deck.md sets, as the slide's words are", async () => {
  const file = written("Muffle notes.pptx", pptxStarter());
  expect((await ao("open", file)).exit).toBe(0);
  const deckMd = join(`${file}.ao`, "deck.md");
  writeFileSync(deckMd, readFileSync(deckMd, "utf8").replace(/^language:.*$/mu, "language: en-GB"));
  expect((await ao("save", file)).exit).toBe(0);
  const path = slidePath(file, 1);
  const notes = "  Muffle the vents before the glost firing.\n  Then read the cones aloud.\n";
  writeFileSync(path, readFileSync(path, "utf8").replace(/^(notes \{[a-z0-9]+\}:)\n?/mu, `$1\n${notes}`));
  const saved = await ao("save", file);
  expect(saved.text).not.toContain("Not written");
  expect(notesLangs(file)).toEqual(["en-GB", "en-GB"]);
});
