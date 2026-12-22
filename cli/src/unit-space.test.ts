// A unit a save writes otherwise than the file's own figures have it, apart from its number where they close it up or
// the other way round, is named in one line of the receipt with what to write, in a Word file and a deck.
import { readFileSync, readdirSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { unitSpaceLine } from "./unit-space.ts";

afterEach(removeCopies);

const LINE = "A unit this save wrote is not set as the file sets it: ";
const units = (text: string): string[] => text.split("\n").filter((l) => l.startsWith(LINE));

async function made(name: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  return file;
}
/** The folder's file `path` changed by `edit` and saved: the receipt's lines of a unit. */
async function saved(file: string, path: string, edit: (was: string) => string): Promise<string[]> {
  const at = join(`${file}.ao`, path);
  writeFileSync(at, edit(readFileSync(at, "utf8")));
  const r = await runAo(["save", file], {});
  expect(r.exit, r.text).toBe(0);
  return units(r.text);
}

describe("a unit set otherwise than the file sets it", () => {
  it("is named in a Word file, once, with the figure as the file would have it", async () => {
    const file = await made("Kiln.docx");
    const first = await saved(file, "body.md", (t) =>
      t.replace("\n", " A full can weighs 20kg and costs 15p.\nHoses are 30p an hour.\n"),
    );
    expect(first).toEqual([]);
    const next = await saved(file, "body.md", (t) => t.replace("costs 15p", "costs 15p, or 18⍽p from April"));
    expect(next).toEqual([`${LINE}"18⍽p" (body.md line 1), where the file has "15p": write "18p".`]);
    expect(await saved(file, "body.md", (t) => t.replace("18⍽p", "18p"))).toEqual([]);
  });

  it("is named in a deck, closed up where the deck sets it apart", async () => {
    const file = await made("Kiln.pptx");
    const slide = (words: string): string =>
      `# slide · layout "Title and Content"\ntitle: What a can weighs\ncontent:\n  • ${words}\n`;
    writeFileSync(join(`${file}.ao`, "slides/02a.md"), slide("A full can weighs 20 kg"));
    expect(units((await runAo(["save", file], {})).text)).toEqual([]);
    writeFileSync(join(`${file}.ao`, "slides/03a.md"), slide("An empty one weighs 2kg"));
    const said = units((await runAo(["save", file], {})).text);
    const [, , third] = readdirSync(join(`${file}.ao`, "slides")).sort();
    expect(said).toEqual([
      `${LINE}"2kg" (slides/${third ?? ""}), where the file has "20 kg": write "2⍽kg".`,
    ]);
  });
});

describe("no unit is named", () => {
  const body = (text: string): [string, string][] => [["body.md", text]];
  const said = (had: string, add: string): string[] =>
    unitSpaceLine([{ at: "body.md line 2", text: add }], body(had), body(`${had}\n${add}`));

  it("where the file has no figure with it, or has it both ways", () => {
    expect(said("The pond holds 40 perch.", "Each weighs 2⍽kg.")).toEqual([]);
    expect(said("One weighs 2kg, one 3 kg.", "Each weighs 2⍽kg.")).toEqual([]);
  });
  it("where the save sets it anew in every place", () => {
    const now = body("One weighs 2⍽kg.");
    expect(unitSpaceLine([{ at: "body.md line 1", text: "One weighs 2⍽kg." }], body("One weighs 2kg."), now)).toEqual([]);
  });
  it("by letters of an anchor, a look or another word", () => {
    expect(said("{abc12p} [indent 12p] Row 12p1 and the 1980s", "{abd34q} We sold 12 plums, 5 in May.")).toEqual([]);
    expect(said("It costs 15p.", "{abd34q} [spaced 18 p] See 12 p.m. and 4 pears.")).toHaveLength(0);
  });
});
