// A slide with no notes takes words cut, with their anchors, from its own text or from another slide's: they are its
// notes' first lines, and gone from where they stood. Where they stand on both lines, the notes get their own.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A deck whose slides 2 and 3 hold three lines each and no notes. */
async function plots(): Promise<string> {
  const file = written("Plots.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const put = (name: string, title: string, lines: readonly string[]): void =>
    writeFileSync(
      join(`${file}.ao`, "slides", name),
      `${['# slide · layout "Title and Content"', `title: ${title}`, "content:", ...lines.map((l) => `  • ${l}`)].join("\n")}\n`,
    );
  put("01a.md", "Leek rows", ["Two rows by the hedge", "Hoe in **May**", "Lift in October"]);
  put("01b.md", "Bean poles", ["Six poles by the wall", "Tie them twice"]);
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  return file;
}

const read = (file: string, n: number): string => readFileSync(slidePath(file, n), "utf8");

/** Puts slide `n`'s line that holds `words` under slide `to`'s notes line, and takes it out of its place where `cut`. */
function put(file: string, n: number, words: string, to: number, cut = true): void {
  const line = read(file, n).split("\n").find((l) => l.includes(words)) ?? "";
  if (cut) writeFileSync(slidePath(file, n), read(file, n).replace(`${line}\n`, ""));
  writeFileSync(slidePath(file, to), read(file, to).replace(/^notes.*$/mu, (l) => `${l}\n  ${line.trim().replace("• ", "")}`));
}

/** The lines under the slide's notes line, without their anchors. */
const notesOn = (file: string, n: number): string[] =>
  (read(file, n).split(/^notes.*\n/mu)[1] ?? "").trimEnd().split("\n").filter((l) => l !== "").map((l) => l.replace(/\{\w+\} ?/u, "").trim());

describe("a slide's first notes", () => {
  it("take a line cut from the slide's own content", async () => {
    const file = await plots();
    put(file, 2, "Hoe in", 2);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(notesOn(file, 2)).toEqual(["Hoe in **May**"]);
    expect(read(file, 2).split(/^notes/mu)[0]).not.toContain("Hoe in");
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("take a line cut from another slide", async () => {
    const file = await plots();
    put(file, 3, "Tie them twice", 2);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(notesOn(file, 2)).toEqual(["Tie them twice"]);
    expect(read(file, 3)).not.toContain("Tie them");
  });

  it("take a copy of a line that stays where it is", async () => {
    const file = await plots();
    put(file, 2, "Lift in October", 2, false);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(notesOn(file, 2)).toEqual(["Lift in October"]);
    expect(read(file, 2).split(/^notes/mu)[0]).toContain("Lift in October");
  });
});
