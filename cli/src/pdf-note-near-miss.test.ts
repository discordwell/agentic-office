// A new line of a PDF's notes.md that is one change from a form a save reads: the answer names that change with the line
// to write, not every form there is, and the line it gives is one the save takes.
import { appendFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { besides, folderLines, removeFolders, textPdf } from "./testing/page-files.ts";

afterEach(removeFolders);

const LIST = "a new note is a line `on {anchor}: text`";

async function opened(): Promise<string> {
  const file = besides({ "lease.pdf": textPdf([{ lines: ["Rent is due on the first."] }, { lines: ["Total due: 640.00"] }]) })["lease.pdf"] ?? "";
  await runAo(["open", file], {});
  return file;
}
/** What a save says of `line`, typed at the end of notes.md. */
async function why(line: string): Promise<string> {
  const file = await opened();
  appendFileSync(join(`${file}.ao`, "notes.md"), `${line}\n`);
  const said = await runAo(["save", file], {});
  expect(said.exit).toBe(1);
  return said.text.split("\n").find((l) => l.startsWith("  notes.md line")) ?? "";
}

it.each([
  [
    "highlight in red on page 1: Do not send this one.",
    'a highlight marks words, and it quotes none: write `highlight in red on page 1 "the words to mark": Do not send this one.`, or `icon in red on page 1: Do not send this one.` for a note that marks no words.',
  ],
  [
    "underline on page 2, 40% down: Check this.",
    'an underline marks words, and it quotes none: write `underline on page 2 "the words to mark": Check this.`, or `icon on page 2, 40% down: Check this.` for a note that marks no words.',
  ],
  [
    'highlight on page 2 "Total due"',
    "a note's own words come after a colon: write `highlight on page 2 \"Total due\": what to say`.",
  ],
  [
    'highlight in pink on page 2 "Total due": Which month?',
    'an ink is red, blue, green, purple or orange, and pink is none: write `highlight on page 2 "Total due": Which month?`.',
  ],
  [
    'highlight in blue "Total due": Which month?',
    'it names no page: write `highlight in blue on page 1 "Total due": Which month?`.',
  ],
])("answers %s with the one change", async (line, answer) => {
  const said = await why(line);
  expect(said).toContain(answer);
  expect(said).not.toContain(LIST);
});

it("takes the line its answer gives", async () => {
  const file = await opened();
  const icon = /`(icon [^`]*)`/u.exec(await why("highlight in red on page 1: Do not send this one."))?.[1] ?? "";
  appendFileSync(join(`${file}.ao`, "notes.md"), `${icon}\n`);
  const said = await runAo(["save", file], {});
  expect({ exit: said.exit, line: folderLines(file, "notes.md").at(-1) }).toEqual({
    exit: 0,
    line: expect.stringMatching(/^\{\w+\} page 1.* in red.*: Do not send this one\.$/u),
  });
});

it("takes a highlight or an icon asked in yellow, the colour each has", async () => {
  const file = await opened();
  appendFileSync(
    join(`${file}.ao`, "notes.md"),
    'highlight in yellow on page 2 "Total due": Which month?\nicon in yellow on page 1: Keep a copy.\n',
  );
  const said = await runAo(["save", file], {});
  expect({ exit: said.exit, saved: said.text.startsWith("Saved lease.pdf: 2 notes") }).toEqual({ exit: 0, saved: true });
});

it("still names every form for a line near none", async () => {
  expect(await why("Please ask about the deposit.")).toContain(LIST);
});
