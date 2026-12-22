// The same change made in two places, as a word struck twice in one pass, gives two ↳ lines that read alike. Each
// stands for the change of its own line: turned into a comment, one or both, it is that one that is set aside, and
// turned back it is that comment that becomes the change again, whatever the other reads.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { between, comments, del, lineOf, marks, p, r, turn } from "./testing/pond.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const WHO = 'w:author="Isolde Varnham" w:date="2026-12-04T11:00:00Z"';
const STRUCK = 'del Isolde Varnham 2026-12-04T11:00:00Z "lent by"';
const loan = (what: string, id: number): string =>
  p(r(`The ${what} is `), del(id, WHO, "lent by"), r(" kept for the slipway."));

/** Two lines, or one with the change twice, "lent by" struck in each place. */
async function opened(...paras: string[]): Promise<string> {
  const file = wordFile("Loan list.docx", paras.join(""));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  return file;
}

const pending = (l: string): boolean => /↳ pending deletion by Isolde Varnham/u.test(l);
const aside = (l: string): boolean => /↳ comment #\d+ by Agent /u.test(l);
/** The nth line `pick` names, turned from one word to another. */
function turnNth(file: string, pick: (l: string) => boolean, n: number, from: string, to: string): void {
  let k = 0;
  turn(file, (l) => pick(l) && ++k === n, from, to);
}
async function saved(file: string): Promise<string> {
  const said = await runAo(["save", file], {});
  expect(said.exit, said.text).toBe(0);
  return said.text;
}
const struckIn = (file: string): Record<string, string[]> => ({
  ladder: marks(between(file, "The ladder", "slipway.")),
  trolley: marks(between(file, "The trolley", "slipway.")),
});

describe("two pending changes that read alike", () => {
  it("are both set aside in one save, each in a comment on its own words", async () => {
    const file = await opened(loan("ladder", 11), loan("trolley", 12));
    turn(file, pending, "pending", "comment");
    await saved(file);
    expect(marks(mainXml(file))).toEqual([]);
    expect(comments(file)).toHaveLength(2);
    for (const what of ["The ladder", "The trolley"])
      expect(lineOf(file, what)).toContain("is lent by kept for the slipway.");
  });

  it("are told apart where one is set aside, and where one of two such comments is made its change", async () => {
    const file = await opened(loan("ladder", 11), loan("trolley", 12));
    turnNth(file, pending, 2, "pending", "comment");
    await saved(file);
    expect(struckIn(file)).toEqual({ ladder: [STRUCK], trolley: [] });
    turn(file, pending, "pending", "comment");
    await saved(file);
    expect(struckIn(file)).toEqual({ ladder: [], trolley: [] });
    turnNth(file, aside, 2, "comment", "pending");
    await saved(file);
    expect(struckIn(file)).toEqual({ ladder: [], trolley: [STRUCK] });
    expect(comments(file)).toHaveLength(1);
  });

  it("are told apart on one line too", async () => {
    const twice = p(
      r("Oars "),
      del(21, WHO, "lent by"),
      r(" us, ropes "),
      del(22, WHO, "lent by"),
      r(" them."),
    );
    const file = await opened(twice);
    turnNth(file, pending, 2, "pending", "comment");
    await saved(file);
    expect(marks(between(file, "Oars", "us, ropes"))).toEqual([STRUCK]);
    expect(marks(between(file, "us, ropes", "them."))).toEqual([]);
    const before = readFileSync(file);
    turn(file, pending, "pending", "comment");
    await saved(file);
    expect(marks(mainXml(file))).toEqual([]);
    expect(readFileSync(file).equals(before)).toBe(false);
  });
});
