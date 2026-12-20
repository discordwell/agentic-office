// A note of ours keeps the words it marks: a line that names other words is refused, and the refusal's last words say
// how a note is moved, its line deleted and a new note written at the other words, which then saves.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { addNotes, letterPage, printedNotes } from "./testing/pdf-written.ts";

afterEach(removeCopies);

const TEXT = "Ask the council who clears it.";

it("says how to move a note when its line names other words, and the move then saves", async () => {
  const file = written(
    "Hedgerow.pdf",
    letterPage([
      "0 g BT /F1 11 Tf 72 700 Td (The ditch by the lane needs clearing.) Tj ET",
      "0 g BT /F1 11 Tf 72 640 Td (The gate on the north side sticks.) Tj ET",
    ]),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  addNotes(file, [`printed on page 1 "The ditch by the lane": ${TEXT}`]);
  expect((await runAo(["save", file], {})).exit).toBe(0);
  const notes = join(`${file}.ao`, "notes.md");
  const line = readFileSync(notes, "utf8")
    .split("\n")
    .find((l) => l.endsWith(TEXT)) ?? "";
  const moved = line.replace('"The ditch by the lane"', '"The gate on the north side"');
  writeFileSync(notes, readFileSync(notes, "utf8").replace(line, moved));
  const refused = (await runAo(["save", file], {})).text;
  expect(refused).toMatch(/the words before its text changed: keep `[^`]+`[^;\n]*; to move it,/u);
  expect(refused).toContain("to move it, delete its line and write a new note at the other words");
  // Done as the refusal says: the line deleted, a new note written at the other words.
  writeFileSync(
    notes,
    readFileSync(notes, "utf8")
      .split("\n")
      .filter((l) => !l.endsWith(TEXT))
      .join("\n") + `\nprinted on page 1 "The gate on the north side": ${TEXT}\n`,
  );
  expect((await runAo(["save", file], {})).exit).toBe(0);
  expect(printedNotes(file).filter((n) => n.text === TEXT).length).toBe(1);
  expect(readFileSync(notes, "utf8")).toMatch(/printed note in blue on "The gate on the north side/u);
});
