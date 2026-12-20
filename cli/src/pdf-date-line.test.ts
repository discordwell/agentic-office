// A PDF save's receipt numbers each line it wrote where the save leaves it: a note written above notes.md's forms is
// laid out after them, and the receipt's line for the note and its line for a date the note gives that the file gives
// nowhere both name the line the note holds after the save.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const LINES = ["Ferry timetable", "Boats leave from the east pier.", "Tickets are sold on board."];

const timetable = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>",
    stream("", LINES.map((l, i) => `BT /F1 12 Tf 72 ${720 - 16 * i} Td (${l}) Tj ET`).join("\n")),
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
  ]);

it("names a new note's line once, as the save leaves notes.md, in its line and in its dates", async () => {
  const file = written("Ferry.pdf", timetable());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const path = join(`${file}.ao`, "notes.md");
  const [head = "", ...rest] = readFileSync(path, "utf8").split("\n");
  const notes = [
    'on page 1 "east pier": Bring a coat.',
    'on page 1 "on board": Cash only.',
    'on page 1 "Ferry timetable": The last boat runs on 14 October 2034.',
  ];
  writeFileSync(path, [head, ...notes, ...rest].join("\n"));
  const saved = await runAo(["save", file], {});
  expect(saved.exit).toBe(0);

  const now = readFileSync(path, "utf8").split("\n");
  const holds = now.findIndex((l) => l.includes("The last boat runs on 14 October 2034.")) + 1;
  const added = /notes\.md line (\d+): a [^\n]* added on page 1, on "Ferry timetable"/u.exec(saved.text)?.[1];
  const dated = /notes\.md line (\d+): "14 October 2034"/u.exec(saved.text)?.[1];
  expect({ added: Number(added), dated: Number(dated) }).toEqual({ added: holds, dated: holds });
});
