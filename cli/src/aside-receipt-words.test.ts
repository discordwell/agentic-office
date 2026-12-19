// The words a set-aside's receipts give are words the file reads, and the edit they name can be made. Two sides of the
// same words set aside in one save each quote the paragraph as the save leaves it. A set-aside turned back in a save
// whose edit of its line rewrites the words its comment is on, though those words stand later in the line too, is
// refused with the edit to undo, as an edit that takes them out is, not held for a turn that would then be refused. An
// insertion alone taken back says what is inserted where, with no empty quote.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { del, ins, lineOf, marks, p, r, turn } from "./testing/pond.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const BEDE = 'w:author="Bede Corrow" w:date="2025-04-02T09:00:00Z"';
const HARL = 'w:author="Harl Vesper" w:date="2025-04-03T10:00:00Z"';
const REST = p(r("Members meet in the long room."));
const setAside = (ls: string[]): string[] =>
  ls.map((l) => l.replace(/↳ pending (deletion|insertion) by/u, "↳ comment $1 by"));

describe("two sides of the same words set aside in one save", () => {
  it("each quote the paragraph as the save leaves it", async () => {
    const dues = (name: string, line: string): string => wordFile(name, line + REST);
    const file = dues("Dues.docx", p(r("Yearly dues are 30 shillings.")));
    const copies = [
      dues("Dues (Bede).docx", p(r("Yearly dues are "), del(11, BEDE, "30"), ins(12, BEDE, "35"), r(" shillings."))),
      dues("Dues (Harl).docx", p(r("Yearly dues are "), del(21, HARL, "30"), ins(22, HARL, "40"), r(" shillings."))),
    ];
    expect((await runAo(["bring", file, ...copies], {})).exit).toBe(0);
    editBody(file, setAside);
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    const quoted = saved.text.split("\n").filter((l) => l.startsWith("- In "));
    expect(quoted).toHaveLength(2);
    for (const l of quoted) expect(l).toMatch(/^- In "Yearly dues are 30 shillings\.", /u);
    expect(lineOf(file, "Yearly dues")).toMatch(/\} Yearly dues are 30 shillings\.$/u);
  });
});

describe("a set-aside turned back beside an edit that rewrites its words, which stand later in the line too", () => {
  it("is refused with the edit to undo, and that done, the next save makes the change", async () => {
    const file = wordFile(
      "Dues.docx",
      p(r("Yearly dues are "), del(11, BEDE, "30"), ins(12, BEDE, "35"), r(" shillings.")) + REST,
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    turn(file, (l) => l.includes("↳ pending deletion by Bede Corrow"), "pending", "comment");
    expect((await runAo(["save", file], {})).exit).toBe(0);
    turn(file, (l) => l.includes("↳ comment #1 by Agent"), "comment", "pending");
    editBody(file, (ls) => ls.map((l) => l.replace("are 30 shillings.", "are 32 shillings, 30 for juniors.")));
    const refused = await runAo(["save", file], {});
    expect(refused.exit).toBe(1);
    expect(refused.text).toContain(
      'Leave the edit for the next save: write "30 shillings." for "32 shillings, 30 for juniors." in line 1 again and save to make this line\'s change.',
    );
    expect(refused.text).not.toContain("Turn that line again");
    expect(mainXml(file)).not.toContain("32 shillings");
    editBody(file, (ls) => ls.map((l) => l.replace("are 32 shillings, 30 for juniors.", "are 30 shillings.")));
    const back = await runAo(["save", file], {});
    expect(back.exit, back.text).toBe(0);
    expect(marks(mainXml(file))).toEqual([
      'del Bede Corrow 2025-04-02T09:00:00Z "30"',
      'ins Bede Corrow 2025-04-02T09:00:00Z "35"',
    ]);
  });
});

describe("an insertion alone set aside and taken back", () => {
  it("says what is inserted where", async () => {
    const file = wordFile("Dues.docx", p(r("Dues are paid at the "), ins(11, BEDE, "spring "), r("meeting.")) + REST);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    turn(file, (l) => l.includes("↳ pending insertion by Bede Corrow"), "pending", "comment");
    expect((await runAo(["save", file], {})).exit).toBe(0);
    turn(file, (l) => l.includes("↳ comment #1 by Agent"), "comment", "pending");
    const back = await runAo(["save", file], {});
    expect(back.exit, back.text).toBe(0);
    expect(back.text).toContain(
      'the comment that says Bede Corrow\'s change is now that change: "spring " is inserted after "the ", pending under Bede Corrow, 2025-04-02.',
    );
    expect(back.text).not.toContain('""');
  });
});
