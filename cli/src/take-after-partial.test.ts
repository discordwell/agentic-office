// Two reviewers' changes set aside in comments, under two paragraphs; one save deletes the first comment's line and
// turns the second's into "accept". That save deletes the first and holds the take for a save of its own; the comments
// are numbered anew, and the held line keeps naming its comment by the number the folder now gives it, so the next
// save makes the change.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { del, ins, lineOf, marks, p, r, undated } from "./testing/pond.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const LENNA = 'w:author="Lenna Brisk" w:date="2025-05-06T09:00:00Z"';
const TOLVER = 'w:author="Tolver Hask" w:date="2025-05-07T10:00:00Z"';

/** The notice with each reviewer's pending replacement set aside in a comment, saved. */
async function bothAside(): Promise<string> {
  const file = wordFile(
    "Hall notice.docx",
    p(r("The hall seats "), del(11, LENNA, "120"), ins(12, LENNA, "140"), r(" people.")) +
      p(r("It opens at "), del(21, TOLVER, "six"), ins(22, TOLVER, "seven"), r(".")),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) => ls.map((l) => l.replace(/↳ pending (deletion|insertion) by/u, "↳ comment $1 by")));
  const aside = await runAo(["save", file], {});
  expect(aside.exit, aside.text).toBe(0);
  return file;
}

describe("a take held by a save that deletes another comment", () => {
  it("names its comment by the number the folder gives after that save, and the next save makes the change", async () => {
    const file = await bothAside();
    editBody(file, (ls) =>
      ls.flatMap((l) => {
        if (l.includes("↳ comment #") && l.includes("Lenna Brisk suggested")) return [];
        return [l.includes("Tolver Hask suggested") ? l.replace("↳ comment ", "↳ accept ") : l];
      }),
    );
    const first = await runAo(["save", file], {});
    expect(first.text).toContain("is saved on its own");
    const held = bodyLines(file).filter((l) => l.includes("↳"));
    expect(held).toHaveLength(1);
    expect(held[0]).toMatch(/^ {2}↳ accept #1 by /u);
    const second = await runAo(["save", file], {});
    expect(second.text).not.toContain("no change was needed");
    expect(second.exit, second.text).toBe(0);
    expect(lineOf(file, "It opens")).toMatch(/\} It opens at seven\.$/u);
    expect(marks(mainXml(file))).toEqual([]);
    expect(undated(file)).toEqual([]);
  });
});
