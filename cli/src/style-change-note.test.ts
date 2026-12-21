// A style line in styles.md that gains or loses a page break before or keep lines together is saved with a receipt
// note that names that change, as it names a change of space or alignment.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A new file with two Heading 2 paragraphs, saved. */
async function twoHeadings(name: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [
    "## Beetles",
    "Beetles hid under the bark.",
    "## Spiders",
    "Spiders spun by the gate.",
    ...ls.filter((l) => l.includes("⟦end of the document⟧")),
  ]);
  expect((await runAo(["save", file], {})).exit).toBe(0);
  return file;
}

/** styles.md's Heading 2 line edited. */
function editHeading(file: string, edit: (line: string) => string): void {
  const path = `${file}.ao/styles.md`;
  const lines = readFileSync(path, "utf8").split("\n");
  writeFileSync(path, lines.map((l) => (l.startsWith("##  ") ? edit(l) : l)).join("\n"));
}

const note = (text: string): string =>
  text.split("\n").find((l) => l.startsWith('- note: style "Heading 2"')) ?? "";

it("names a page break before added to a style", async () => {
  const file = await twoHeadings("Bark notes.docx");
  editHeading(file, (l) => `${l.replace(/ · \d+ lines?$/u, "")} · page break before`);
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  expect(note(out.text)).toMatch(/^- note: style "Heading 2": page break before off → on; its 2 /u);
});

it("names keep lines together taken off a style", async () => {
  const file = await twoHeadings("Gate notes.docx");
  editHeading(file, (l) => l.replace(" · keep lines together", ""));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  expect(note(out.text)).toMatch(/^- note: style "Heading 2": keep lines together on → off; /u);
});
