// A piece of a PDF has one anchor: a form's field, a page, a note. It is the same at every open of
// the same file, on every machine, and through a save, a close and another program's save, which gives every object of
// the file another number.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, beforeEach, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { anchoredLines, anchorOf, backOnThisMachine, onAnotherMachine } from "./testing/anchors.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { textPdf } from "./testing/page-files.ts";

beforeEach(onAnotherMachine);
afterEach(() => {
  removeCopies();
  backOnThisMachine();
});

/** A form of two pages, one line alike on both, two fields and a person's note; `spare` objects stand before those. */
function pass(spare: number, first = "Boat pass"): Uint8Array {
  const at = 8 + spare;
  const field = (n: string, y: number): string =>
    `<< /Type /Annot /Subtype /Widget /FT /Tx /T (${n}) /TU (${n}) /Rect [200 ${y} 420 ${y + 20}] /F 4 /DA (/Helv 11 Tf 0 g) /P 3 0 R >>`;
  return textPdf(
    [
      {
        lines: [first, "Skipper", "Berth", "Show this pass at the gate."],
        keys: ` /Annots [${at} 0 R ${at + 1} 0 R ${at + 2} 0 R]`,
      },
      { lines: ["Rules of the slip", "No fires on the pontoons.", "Show this pass at the gate."] },
    ],
    ` /AcroForm << /Fields [${at} 0 R ${at + 1} 0 R] /DR << /Font << /Helv 7 0 R >> >> /DA (/Helv 0 Tf 0 g) >>`,
    [
      ...Array.from({ length: spare }, () => "<< /Kept (nothing) >>"),
      field("skipper", 696),
      field("berth", 678),
      "<< /Type /Annot /Subtype /Text /Rect [560 740 580 760] /Contents (Ask for the berth's number.) /T (Clerk) /P 3 0 R >>",
    ],
  );
}

const lines = (file: string): string[] => anchoredLines(file).map((l) => `${l.anchor} ${l.rest}`);
const anchors = (file: string): string[] => anchoredLines(file).map((l) => l.anchor);

it("has the same anchors at every open and on every machine, no two alike", async () => {
  const file = written("Pass.pdf", pass(0));
  await ao("open", file);
  const first = lines(file);
  await ao("close", file);
  await ao("open", file);
  const second = lines(file);
  onAnotherMachine();
  const copy = copied(file, "Pass.pdf");
  await ao("open", copy);
  expect(first).toHaveLength(5);
  expect({ second, elsewhere: lines(copy) }).toEqual({ second: first, elsewhere: first });
  expect(new Set(anchors(file)).size).toBe(first.length);
});

it("keeps every anchor through a save and a close, a filled field's and a new note's too", async () => {
  const file = written("Pass.pdf", pass(0));
  await ao("open", file);
  const before = anchors(file);
  const fields = join(`${file}.ao`, "fields.md");
  writeFileSync(fields, readFileSync(fields, "utf8").replace(/^(\{\w+\} .*berth.*:) *$/imu, "$1 14 east"));
  appendFileSync(join(`${file}.ao`, "notes.md"), 'on page 1 "gate": Which gate?\n');
  const saved = await ao("save", file);
  expect(saved.text).toContain("14 east");
  const after = lines(file);
  expect(after).toHaveLength(before.length + 1);
  expect(anchors(file)).toEqual(expect.arrayContaining(before));
  await ao("close", file);
  await ao("open", file);
  expect(lines(file)).toEqual(after);
});

it.each([
  ["while the folder is open", false],
  ["after a close", true],
])("keeps the anchor of each piece another program left alone, its objects numbered anew %s", async (_, closed) => {
  const file = written("Pass.pdf", pass(0));
  await ao("open", file);
  const pieces = ["Skipper:", "Berth:", "Ask for the berth's number.", "Rules of the slip"];
  const anchorsNow = (): string[] => pieces.map((words) => anchorOf(file, words));
  const before = anchorsNow();
  const all = anchors(file);
  if (closed) await ao("close", file);
  writeFileSync(file, pass(3, "Boat pass for one week"));
  await ao("open", file);
  expect(anchorsNow()).toEqual(before);
  expect(anchors(file).filter((a) => !all.includes(a))).toEqual([anchorOf(file, "page 1 · ")]);
});
