// A deck as python-pptx writes one (testing/python-pptx-notes.py made the file): speaker notes on three of its four
// slides, its notes master related to the presentation but listed in no p:notesMasterIdLst, and each notes slide's
// slide number placeholder with no text body. ao reads it whole, shows each slide's notes and saves a change to one;
// a deck whose notes master is missing reads its notes all the same.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import type { PartName } from "@agentic-office/types";
import {
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import { ao, edit, notesOf, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const FIXTURE = join(import.meta.dirname, "testing/python-pptx-notes.pptx");
/** Each slide's notes as the script wrote them, a paragraph a line; slide 3 has none. */
const NOTES: readonly (readonly [number, readonly string[]])[] = [
  [1, ["Open with the one decision we need today."]],
  [2, ["Two points only.", "Keep the second one short."]],
  [4, ["Ask for the decision, then stop."]],
];

/** The fixture with every relationship to its notes master pointed at a part the package lacks. */
function withoutNotesMaster(): Uint8Array {
  const o = openPackage(new Uint8Array(readFileSync(FIXTURE)), DEFAULT_LIMITS, ["presentation"]);
  if (!o.ok) throw new Error(o.refusal.reason);
  const rels = [
    "/ppt/_rels/presentation.xml.rels",
    ...[1, 2, 3].map((k) => `/ppt/notesSlides/_rels/notesSlide${k}.xml.rels`),
  ] as PartName[];
  const edits = rels.flatMap((part) => {
    const x = partXml(o.doc, part);
    if (x === undefined || !x.ok || !x.xml.text.includes("notesMaster1.xml")) return [];
    return [{ part, text: x.xml.text.replaceAll("notesMaster1.xml", "notesMaster9.xml") }];
  });
  if (edits.length !== rels.length)
    throw new Error("a part that relates to the notes master is missing");
  const r = replaceParts(o.doc, edits);
  if (!r.ok) throw new Error(r.refusal.reason);
  return savePackage(r.doc);
}

const notesShown = (file: string, n: number): string =>
  notesOf(readFileSync(slidePath(file, n), "utf8"));

describe("a deck python-pptx wrote", () => {
  it("opens, shows each slide's speaker notes, and saves a change to one", async () => {
    const file = written("Deck.pptx", new Uint8Array(readFileSync(FIXTURE)));
    expect((await ao("open", file)).exit).toBe(0);
    for (const [n, lines] of NOTES) for (const l of lines) expect(notesShown(file, n)).toContain(l);
    edit(file, 4, /then stop\.$/u, (l) => l.replace("then stop.", "then wait."));
    expect((await ao("save", file)).exit).toBe(0);
    expect(notesOf(await reread(file, 4))).toContain("Ask for the decision, then wait.");
  });

  it("with its notes master missing, opens and shows each slide's notes", async () => {
    const file = written("Deck.pptx", withoutNotesMaster());
    expect((await ao("open", file)).exit).toBe(0);
    for (const [n, lines] of NOTES) for (const l of lines) expect(notesShown(file, n)).toContain(l);
  });
});
