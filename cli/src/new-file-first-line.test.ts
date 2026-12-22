// The empty line of a new Word file, left at the head of body.md with the words typed under it, does not become a
// blank line over the title: the first line under it takes its place, a table's too. A file that held words, and an
// empty line a person has in one, stay as they are.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

const bodyOf = (file: string): string[] =>
  readFileSync(join(`${file}.ao`, "body.md"), "utf8").trimEnd().split("\n");
/** The body's lines without their anchors, and without the end's. */
const words = (file: string): string[] =>
  bodyOf(file).map((l) => l.replace(/^\{[0-9a-z]{6}\} ?/u, "")).slice(0, -1);

/** The body rewritten from its own lines, and saved: the receipt. */
async function rewritten(file: string, lines: (was: string[]) => string[]): Promise<string> {
  writeFileSync(join(`${file}.ao`, "body.md"), `${lines(bodyOf(file)).join("\n")}\n`);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit, r.text).toBe(0);
  return r.text;
}

/** A new file whose own empty line stays over these lines, saved. */
async function under(...lines: string[]): Promise<{ file: string; text: string }> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "note.docx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  return { file, text: await rewritten(file, ([first = "", end = ""]) => [first, ...lines, end]) };
}

describe("the empty line of a new file, with words under it", () => {
  it("gives its place to the title, whose line the receipt names", async () => {
    const { file, text } = await under("[Title] Goose fair", "", "Bring a basket on 3 May 2041.");
    expect(words(file)).toEqual(["[Title] Goose fair", "Bring a basket on 3 May 2041."]);
    expect(text).toContain('- body.md line 2: added "Goose fair"');
    expect(text).toContain('- body.md line 4: "3 May 2041"');
  });

  it("goes over a list, and over a table", async () => {
    const list = await under("- Baskets", "- Twine");
    expect(words(list.file)).toEqual(["- ⟨•⟩ Baskets", "- ⟨•⟩ Twine"]);
    const table = await under("| Goose | Weight |", "| --- | --- |", "| Grey | 5 kg |");
    expect(words(table.file)[0]).toMatch(/⟦table/u);
  });

  it("stays in a file that held words before, as a person left it", async () => {
    const { file } = await under("Goose fair");
    await rewritten(file, ([first = "", end = ""]) => [first, "Bring a basket.", end]);
    expect(words(file)).toEqual(["Goose fair", "Bring a basket."]);
  });
});
