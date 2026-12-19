// A line under the document's last paragraph that a save does not write stays under that paragraph, above the
// body's last line, ⟦end of the document⟧: a set-aside comment turned back, or a change set aside, beside an edit of
// another paragraph is saved alone by the next save, and a refused comment line is fixed in place.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { del, lineOf, marks, p, r, turn, undated } from "./testing/pond.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const JORY = 'w:author="Jory Pascoe" w:date="2025-07-21T08:45:00Z"';
const END = /^\[[^\]]*\] ⟦end of the document⟧$/u;

/** The tide notice, its last paragraph holding Jory's pending deletion of " night", open in a folder. */
async function notice(): Promise<string> {
  const file = wordFile(
    "Tides.docx",
    [p(r("The tide tables are posted weekly.")), p(r("Bring a lamp to the"), del(31, JORY, " night"), r(" walk."))].join(""),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  return file;
}

/** The body's lines with words, the last one first checked to be the end line. */
function laidOut(file: string): string[] {
  const lines = bodyLines(file).filter((l) => l.trim() !== "");
  expect(lines.at(-1)).toMatch(END);
  return lines;
}

const weekly = (ls: string[]): string[] => ls.map((l) => l.replace("posted weekly", "posted daily"));

describe("a line under the last paragraph that a save does not write", () => {
  it("is a set-aside turned back beside another edit: it stays above the end line, and the next save takes it", async () => {
    const file = await notice();
    turn(file, (l) => l.includes("by Jory Pascoe"), "pending", "comment");
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(undated(file)).toEqual(['Agent: Jory Pascoe suggested: delete " night"']);
    turn(file, (l) => l.includes("to make it Jory Pascoe's change"), "comment", "pending");
    editBody(file, weekly);
    const held = await runAo(["save", file], {});
    expect(held.exit, held.text).toBe(1);
    expect(held.text).toContain("a save with no other edit makes the change");
    const lines = laidOut(file);
    expect(lines.at(-3)).toMatch(/^\{[0-9a-z]{6}\} Bring a lamp to the night walk\.$/u);
    expect(lines.at(-2)).toMatch(/^ {2}↳ pending #1 by Agent on " night" .*Jory Pascoe suggested: delete " night"$/u);
    const next = await runAo(["save", file], {});
    expect(next.exit, next.text).toBe(0);
    expect(marks(mainXml(file))).toEqual(['del Jory Pascoe 2025-07-21T08:45:00Z " night"']);
    expect(lineOf(file, "The tide tables")).toMatch(/\} The tide tables are posted daily\.$/u);
    expect(undated(file)).toEqual([]);
  });

  it("is a change set aside beside another edit: it stays above the end line, and the next save sets it aside", async () => {
    const file = await notice();
    turn(file, (l) => l.includes("by Jory Pascoe"), "pending", "comment");
    editBody(file, weekly);
    const held = await runAo(["save", file], {});
    expect(held.exit, held.text).toBe(1);
    expect(held.text).toContain("a save with no other edit makes the comment");
    const lines = laidOut(file);
    expect(lines.at(-2)).toMatch(/^ {2}↳ comment deletion by Jory Pascoe, 2025-07-21: " night"$/u);
    const next = await runAo(["save", file], {});
    expect(next.exit, next.text).toBe(0);
    expect(marks(mainXml(file))).toEqual([]);
    expect(undated(file)).toEqual(['Agent: Jory Pascoe suggested: delete " night"']);
    laidOut(file);
  });

  it("is a refused comment: it stays above the end line, and taken out, nothing is left to save", async () => {
    const file = await notice();
    editBody(file, (ls) =>
      weekly(ls).flatMap((l) => (l.includes("by Jory Pascoe") ? [l, '  ↳ comment on "zebra": Check this.'] : [l])),
    );
    const held = await runAo(["save", file], {});
    expect(held.exit, held.text).toBe(1);
    expect(laidOut(file).at(-2)).toBe('  ↳ comment on "zebra": Check this.');
    editBody(file, (ls) => ls.filter((l) => !l.includes("zebra")));
    const next = await runAo(["save", file], {});
    expect(next.exit, next.text).toBe(0);
    expect(next.text).toContain("Nothing to save");
  });
});
