// notes.md lists each note with where it stands. One on no words, as a person drops an icon beside a line or on an
// empty part of the page, is listed with the words of the line it is level with, or how far down its page it is, as a
// new note's line places one, so the person's "is this still nine?" can be read without the page.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { addNotes } from "./testing/pdf-written.ts";

afterEach(removeCopies);

const BOATS = "The lake keeps nine boats for hire.";
const TICKET = "A season ticket covers two people in one boat.";
/** A sticky note or a box another person left, `y` its /Rect's top on a page 792 points high. */
const left = (kind: string, x: number, y: number, text: string): string =>
  `<< /Type /Annot /Subtype /${kind} /Rect [${x} ${y - 20} ${x + 20} ${y}] /T (Odo Pelt) /M (D:20301102091500Z) /Contents (${text}) /F 4 >>`;
const marked = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R 7 0 R 8 0 R 9 0 R] >>",
    stream(
      "",
      `0 g BT /F1 11 Tf 72 700 Td (${BOATS}) Tj ET BT /F1 11 Tf 72 640 Td (${TICKET}) Tj ET`,
    ),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    left("Text", 270, 714, "Is this still nine?"),
    left("Text", 560, 652, "Ask at the office."),
    left("Text", 300, 396, "A map would go well here."),
    left("Square", 100, 198, "Leave this space."),
  ]);

/** The listed line of the note that says `text`, without its anchor. */
const listed = (file: string, text: string): string =>
  readFileSync(join(`${file}.ao`, "notes.md"), "utf8")
    .split("\n")
    .find((l) => l.startsWith("{") && l.endsWith(text))
    ?.replace(/^\{\w+\} /u, "") ?? "";

it("lists another person's note with the line it is level with, or how far down its page it is", async () => {
  const file = written("Boats.pdf", marked());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const by = "by Odo Pelt, 2030-11-02 (read only)";
  expect(listed(file, "Is this still nine?")).toBe(
    `page 1, note level with "${BOATS}", ${by}: Is this still nine?`,
  );
  expect(listed(file, "Ask at the office.")).toBe(
    `page 1, note level with "${TICKET}", ${by}: Ask at the office.`,
  );
  // Its top at 396 of 792 points, and at 594 from the top.
  expect(listed(file, "A map would go well here.")).toBe(
    `page 1, 50% down, note, ${by}: A map would go well here.`,
  );
  expect(listed(file, "Leave this space.")).toMatch(/^page 1, 75% down, loose shape .*, by Odo Pelt/u);
});

it("lists a note a save put at a height of its page there, and takes a change of its words", async () => {
  const file = written("Boats.pdf", marked());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  addNotes(file, ["on page 1, 90% down: Is there a map?"]);
  expect((await runAo(["save", file], {})).exit).toBe(0);
  expect(listed(file, "Is there a map?")).toMatch(/^page 1, 90% down, note, \d{4}-\d\d-\d\d: /u);

  const notes = join(`${file}.ao`, "notes.md");
  const now = readFileSync(notes, "utf8").replace("Is there a map?", "Is there a map of the lake?");
  writeFileSync(notes, now);
  const said = await runAo(["save", file], {});
  expect({ exit: said.exit, unwritten: said.text.includes("Not written") }).toEqual({
    exit: 0,
    unwritten: false,
  });
  expect(listed(file, "Is there a map of the lake?")).toMatch(/^page 1, 90% down, note, /u);
});
