// A PDF save's receipt says only what is so: a highlight's words end where its marks end, a one-letter word before a
// comma among them, and what it proves unchanged of the notes is the notes the file held before the save.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { addNotes, letterPage } from "./testing/pdf-written.ts";

afterEach(removeCopies);

/** Each word drawn by itself, as some tools write a line. */
const WORDS = "the rules apply to sections x, y and z, on the terms below.".split(" ");
let x = 72;
const LINE = letterPage(
  WORDS.map((w) => {
    const at = x;
    x += w.length * 5 + 4;
    return `0 g BT /F1 9 Tf ${at} 700 Td (${w}) Tj ET`;
  }),
);

it("quotes a highlight to its last word, a one-letter word before a comma", async () => {
  const file = written("Scree.pdf", LINE);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  addNotes(file, ['on page 1 "apply to sections x, y and z": all three.']);
  const r = await runAo(["save", file], {});
  expect(r.exit, r.text).toBe(0);
  expect(r.text).toContain('on "apply to sections x, y and z";');
});

it("proves unchanged the notes the file held, not the notes, on a save that adds one", async () => {
  const file = written("Scree.pdf", LINE);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  addNotes(file, ['on page 1 "the rules": which rules?']);
  expect((await runAo(["save", file], {})).exit).toBe(0);
  addNotes(file, ['on page 1 "on the terms below": see page 2.']);
  const r = await runAo(["save", file], {});
  expect(r.text).toMatch(/a note added on page 1/u);
  const proven = r.text.split("\n").find((l) => l.startsWith("Proven unchanged:")) ?? "";
  expect(proven).not.toMatch(/the notes[,.]/u);
  expect(proven).toContain("the note already in the file");
});
