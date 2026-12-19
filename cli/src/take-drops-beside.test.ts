// A save that deletes the line of a clash's other set-aside side and turns this side's line into "accept" or
// "pending" is the take alone: the take deletes that other comment itself, so the save makes the change in one. A
// set-aside comment on other words of the same line, deleted beside a take, is no part of it: refused, with the
// saves that make both.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { del, ins, lineOf, marks, p, r, undated } from "./testing/pond.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const BEDE = 'w:author="Bede Corrow" w:date="2025-04-02T09:00:00Z"';
const HARL = 'w:author="Harl Vesper" w:date="2025-04-03T10:00:00Z"';
const REST = p(r("Members meet in the long room."));
const BEDE_SAID = 'Agent: Bede Corrow suggested: replace "30" with "35"';
const HARL_SAID = 'Agent: Harl Vesper suggested: replace "30" with "40"';

const dues = (name: string, line: string): string => wordFile(name, line + REST);

/** The dues notice brought from two copies whose reviewers replace "30", each side then set aside in a comment. */
async function bothAside(): Promise<string> {
  const file = dues("Dues.docx", p(r("Yearly dues are 30 shillings.")));
  const copies = [
    dues("Dues (Bede).docx", p(r("Yearly dues are "), del(11, BEDE, "30"), ins(12, BEDE, "35"), r(" shillings."))),
    dues("Dues (Harl).docx", p(r("Yearly dues are "), del(21, HARL, "30"), ins(22, HARL, "40"), r(" shillings."))),
  ];
  const b = await runAo(["bring", file, ...copies], {});
  expect(b.exit, b.text).toBe(0);
  editBody(file, (ls) => ls.map((l) => l.replace(/↳ pending (deletion|insertion) by/u, "↳ comment $1 by")));
  const aside = await runAo(["save", file], {});
  expect(aside.exit, aside.text).toBe(0);
  expect(undated(file).sort()).toEqual([BEDE_SAID, HARL_SAID]);
  return file;
}

/** The ↳ comment line whose words hold `said` deleted, and the one whose words hold `take` turned into `verb`. */
const dropAndTake = (file: string, said: string, take: string, verb: string): void =>
  editBody(file, (ls) =>
    ls.flatMap((l) => {
      if (!l.includes("↳ comment #")) return [l];
      if (l.includes(said)) return [];
      return [l.includes(take) ? l.replace("↳ comment ", `↳ ${verb} `) : l];
    }),
  );

describe("a clash's other set-aside side deleted beside a take of this side", () => {
  it("turned into accept, makes the change in one save, the other comment gone", async () => {
    const file = await bothAside();
    dropAndTake(file, "Bede Corrow suggested", "Harl Vesper suggested", "accept");
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text).toContain(
      `Deleted, as it says a change of the same words: the comment that reads ${BEDE_SAID.replace("Agent: ", "")}.`,
    );
    expect(lineOf(file, "Yearly dues")).toMatch(/\} Yearly dues are 40 shillings\.$/u);
    expect(marks(mainXml(file))).toEqual([]);
    expect(undated(file)).toEqual([]);
    expect((await runAo(["save", file], {})).text).toMatch(/^Nothing to save/u);
  });

  it("turned into pending, makes it the reviewer's pending change under their date", async () => {
    const file = await bothAside();
    dropAndTake(file, "Bede Corrow suggested", "Harl Vesper suggested", "pending");
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(marks(mainXml(file))).toEqual([
      'del Harl Vesper 2025-04-03T10:00:00Z "30"',
      'ins Harl Vesper 2025-04-03T10:00:00Z "40"',
    ]);
    expect(undated(file)).toEqual([]);
  });
});

describe("a set-aside comment on other words of the line deleted beside a take", () => {
  it("is refused, naming the line, with nothing written", async () => {
    const file = wordFile(
      "Dues.docx",
      p(
        r("Yearly dues are "),
        del(11, BEDE, "30"),
        ins(12, BEDE, "35"),
        r(" shillings, paid in "),
        del(21, HARL, "May"),
        ins(22, HARL, "June"),
        r("."),
      ) + REST,
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (ls) => ls.map((l) => l.replace(/↳ pending (deletion|insertion) by/u, "↳ comment $1 by")));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    const at = bodyLines(file).findIndex((l) => l.includes("Bede Corrow suggested")) + 1;
    dropAndTake(file, "Bede Corrow suggested", "Harl Vesper suggested", "accept");
    const refused = await runAo(["save", file], {});
    expect(refused.exit).toBe(1);
    expect(refused.text).toContain(`body.md line ${at}: comment #1's line is deleted`);
    expect(refused.text).toContain("put its line back and save, then delete it in a save of its own");
    expect(undated(file).sort()).toEqual([
      'Agent: Bede Corrow suggested: replace "30" with "35"',
      'Agent: Harl Vesper suggested: replace "May" with "June"',
    ]);
  });
});
