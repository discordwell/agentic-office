// A note ao adds to a PDF carries the name a save's --author gives, as a Word file's tracked changes do, and no name
// where it gives none: a tracked change needs one in Word, a note does not, and the file goes out under its sender's.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { addNotes, letterPage } from "./testing/pdf-written.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const LINE = "The kiln at Wenmoor was fired on Monday.";

/** The /T of each note the saved PDF defines, at each object's last definition; "" for a note with none. */
function noteAuthors(file: string): string[] {
  const bodies = new Map<number, string>();
  for (const m of readFileSync(file, "latin1").matchAll(/(\d+) 0 obj\b([\s\S]*?)endobj/gu))
    bodies.set(Number(m[1]), m[2] ?? "");
  return [...bodies.values()]
    .filter((b) => /\/Subtype\s*\/(?:Text|Highlight|Underline|FreeText)\b/u.test(b))
    .map((b) => /\/T\s*\(((?:\\.|[^\\)])*)\)/u.exec(b)?.[1] ?? "");
}

/** The authors of the tracked changes a save of a Word file writes, given `args` after its name. */
async function wordAuthors(args: readonly string[]): Promise<string[]> {
  const file = wordFile("Kiln log.docx", `<w:p><w:r><w:t>${LINE}</w:t></w:r></w:p>`);
  expect((await runAo(["open", file, "--track"], {})).exit).toBe(0);
  editBody(file, (lines) => lines.map((l) => l.replace("Monday", "Tuesday")));
  expect((await runAo(["save", file, ...args], {})).exit).toBe(0);
  return [...new Set([...mainXml(file).matchAll(/w:author="([^"]*)"/gu)].map((m) => m[1] ?? ""))];
}

/** The authors of a note a save adds to a PDF, given `args` after its name. */
async function pdfAuthors(args: readonly string[]): Promise<string[]> {
  const file = written("Kiln log.pdf", letterPage([`0 g BT /F1 11 Tf 72 700 Td (${LINE}) Tj ET`]));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  addNotes(file, ['on page 1 "fired on Monday": It was fired on Tuesday, by the shed book.']);
  expect((await runAo(["save", file, ...args], {})).exit).toBe(0);
  return [...new Set(noteAuthors(file))];
}

describe("a PDF note's author", () => {
  it("is left out when the save names no one, where a Word file's tracked changes still carry a name", async () => {
    const word = await wordAuthors([]);
    expect(word).toHaveLength(1);
    expect(word[0]).not.toBe("");
    expect(await pdfAuthors([])).toEqual([""]);
  });

  it("is the person a save's --author names, as a Word file's changes take it", async () => {
    const named = ["--author", "Wenna Quarnby"];
    expect(await wordAuthors(named)).toEqual(["Wenna Quarnby"]);
    expect(await pdfAuthors(named)).toEqual(["Wenna Quarnby"]);
  });
});
