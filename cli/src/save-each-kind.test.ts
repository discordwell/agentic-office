// What holds of a save of a file of every kind: whose name it signs with, that it writes a whole file or none, and that
// it says how far it is where it takes long.
import type { PartName } from "@agentic-office/types";
import { DEFAULT_LIMITS, openPackage, partBytes, replaceParts, savePackage } from "@agentic-office/service/core";
import { DiskVersionDoor } from "@agentic-office/host/door";
import { appendFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, test, vi } from "vitest";
import { each } from "../../calls/src/testing/each.ts";
import { partOf } from "../../calls/src/testing/word.ts";
import { cell, file, grid, p, under, written as typedAs } from "../../calls/src/testing/word-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { ao, bytesAt, folderOf, folderText, KINDS, LET, put, typed, type Kind } from "./testing/kinds.ts";
import { openedOn, savedOn } from "./testing/word-saved.ts";

afterEach(() => {
  vi.restoreAllMocks();
  removeCopies();
});

test("the author that is named signs a new comment, note and tracked change as it was typed, brackets and all, and a comment's initials are the name's", async () => {
  const notes: Readonly<Partial<Record<Kind, (path: string) => void>>> = {
    "a workbook": (path) => appendFileSync(join(folderOf(path), "sheets/Slips.md"), "  note on B2: Counted twice.\n"),
    "a PDF": (path) => appendFileSync(join(folderOf(path), "notes.md"), 'on page 1 "Skelby Sailing": Who is this?\n'),
  };
  for (const [author, initials] of [["Wenna Quarnby", "WQ"], ["Wenna Quarnby (Kilnholm)", "WQ"], ["(Kilnholm)", "K"]] as const) {
    const s = await savedOn(await openedOn(file(p("The kiln was fired on Monday.")), "Kiln.docx", "--track"), (l) => under("The kiln", '  ↳ comment on "kiln": Which kiln?')(typedAs(["Monday", "Tuesday"])(l)), "--author", author);
    expect(partOf(s.bytes, "/word/comments.xml")).toMatch(new RegExp(`w:author="${author.replace(/[()]/gu, "\\$&")}"[^>]*w:initials="${initials}"`, "u"));
    expect(new Set([...partOf(s.bytes).matchAll(/w:author="([^"]*)"/gu)].map((m) => m[1]))).toEqual(new Set([author]));
    for (const [kind, note] of Object.entries(notes)) {
      const path = put(kind as Kind);
      await ao("open", path);
      note(path);
      const saved = await ao("save", path, "--author", author);
      expect([kind, saved.exit], saved.text).toEqual([kind, 0]);
      const fresh = written(KINDS[kind as Kind].name, bytesAt(path));
      await ao("open", fresh);
      expect(folderText(fresh)).toContain(author);
    }
  }
});

test("a file whose save would hold a part that no program reads is not written, and the folder keeps what was typed", () => each<Kind>([["a Word file"], ["a workbook"], ["a deck"]], async (kind) => {
  const path = put(kind);
  await ao("open", path);
  typed(path, LET, "Dunmarrow Sailing 12");
  const loose = "/drawings/loose.vml" as PartName;
  const spoilt = (bytes: Uint8Array): Uint8Array => {
    const o = openPackage(bytes, DEFAULT_LIMITS, ["wordprocessing", "spreadsheet", "presentation"]);
    if (!o.ok) throw new Error(o.refusal.detail);
    if (partBytes(o.doc, loose) !== undefined) throw new Error("the part is there already");
    const r = replaceParts(o.doc, [{ part: loose, bytes: new TextEncoder().encode("<xml><v:shape/></xml>") }]);
    if (!r.ok) throw new Error(r.refusal.detail);
    return savePackage(r.doc);
  };
  const real = DiskVersionDoor.prototype.commitWrite;
  vi.spyOn(DiskVersionDoor.prototype, "commitWrite").mockImplementation(function (this: DiskVersionDoor, input) {
    return real.call(this, { ...input, bytes: spoilt(input.bytes) });
  });
  const r = await ao("save", path);
  expect([r.exit, r.text]).toEqual([1, expect.stringMatching(/^Not saved: \S+ is as it was[\s\S]*\/drawings\/loose\.vml/u)]);
  expect([bytesAt(path), folderText(path).includes("Dunmarrow")]).toEqual([KINDS[kind].bytes, true]);
  vi.restoreAllMocks();
  expect((await ao("save", path)).exit).toBe(0);
}));

test("a save that touches more than two thousand places of a file is one save, and one undo takes it back", async () => {
  const rows = Array.from({ length: 410 }, (_, k) => [`${k + 1}`, `Barley ${k + 1}`, "9", "6", "3"].map((t) => cell(t)).join(""));
  const seeds = file(p("Seed store"), grid("", ...rows), p("Counted."));
  const s = await savedOn(await openedOn(seeds, "Seeds.docx"), (l) => l.map((x) => x.replace(/^(\{\w+\} )(?:\[([^\]]*)\] )?(?=⟦table)/u, "$1[cells 2 pt after · $2] ")));
  expect([s.exit, partOf(s.bytes).match(/<w:spacing [^>]*w:after="40"/gu)?.length], s.said.slice(0, 300)).toEqual([0, 410 * 5]);
  expect([(await ao("undo", s.path)).exit, bytesAt(s.path)]).toEqual([0, seeds]);
});

test("a save that takes out most of a text names the way to a new file in its look", async () => {
  const s = await savedOn(await openedOn(file(...Array.from({ length: 10 }, (_, k) => p(`Part ${k + 1} of the statement.`))), "Statement.docx"), (l) => l.filter((x) => !/Part (?:[3-9]|10) /u.test(x)));
  expect(s.said).toContain('ao new "<new>.docx" --like "Statement.docx"');
});
