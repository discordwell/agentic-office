// ao check on a fact that a file gives twice under one label, in a summary's row and in the clause of that heading, in
// whatever words each has it, once one of the two changed alone.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para, run } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

type Clause = readonly [label: string, short: string, text: string];
const CLAUSES: readonly Clause[] = [
  ["Notice", "3 months", "Either side may end this hire by three months' notice in writing."],
  ["Fee", "£1.2k", "The hirer pays £1,200.00 on signing."],
  ["Hand over", "Noon", "The skiff is handed over at 12:00 at the slip."],
];
const table = (rows: readonly (readonly string[])[]): string => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid>${rows.map((r) => `<w:tr>${r.map((c) => `<w:tc><w:p>${run(c)}</w:p></w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`;
const heading = (text: string): string => para(text, "Heading1");

/** A hire with its terms in short on top and in full below, each under its heading. */
const hire = (clauses: readonly Clause[], end = ""): string =>
  wordFile("Hire.docx", `${table(clauses.map(([label, short]) => [label, short]))}${clauses.map(([label, , text], k) => heading(`${k + 1}. ${label}`) + para(text)).join("")}${end}`);
const withClause = (n: number, short: string, text: string): Clause[] => CLAUSES.map((c, k) => (k === n ? [c[0], short, text] : c));
async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("where both gave the same"));
}

it.each([
  [0, "Either side may end this hire by six months' notice in writing.", '"Notice | 3 months"): it gives "3 months" yet, and ', 'gives "six months" now'],
  [1, "The hirer pays £1,450.00 on signing.", '"Fee | £1.2k"): it gives "£1.2k" yet, and ', 'gives "£1,450.00" now'],
  [2, "The skiff is handed over at 14:00 at the slip.", '"Hand over | Noon"): it gives "Noon" yet, and ', 'gives "14:00" now'],
])("names the row that a changed clause left, whatever the words: %i", async (n, text, left, gives) => {
  const [, short = ""] = CLAUSES[n] ?? [];
  const lines = await said(hire(withClause(n, short, text)), hire(CLAUSES));
  expect(lines).toEqual([expect.stringContaining(left)]);
  expect(lines[0]).toContain(`${gives}, where both gave the same. Make the two agree, or, if these words are meant to stay, name it in your reply.`);
});

it("names the clause that a changed row left", async () => {
  const [, , text = ""] = CLAUSES[0] ?? [];
  expect(await said(hire(withClause(0, "6 months", text)), hire(CLAUSES))).toEqual([expect.stringMatching(/three months' notice in writing\."\): it gives "three months" yet, and .*"Notice \| 6 months"\) gives "6 months" now/u)]);
});

it("names a sentence that has a row's own words and the value it had", async () => {
  const file = (fee: string): string => wordFile("Hire.docx", `${table([["Winter storage fee", fee], ["Berth", "B12"]])}${para("The winter storage fee of £320 falls due when she is laid up.")}`);
  expect(await said(file("£360"), file("£320"))).toEqual([expect.stringMatching(/winter storage fee of £320 .*"\): it gives "£320" yet, and .*"Winter storage fee \| £360"\) gives "£360" now/u)]);
});

it("names none where both went, the old value is told as such, or the label stands for two things", async () => {
  const six = "Either side may end this hire by six months' notice in writing.";
  expect(await said(hire(withClause(0, "6 months", six)), hire(CLAUSES))).toEqual([]);
  expect(await said(hire(withClause(0, "3 months", `${six} Until now it was three months.`)), hire(CLAUSES))).toEqual([]);
  const twice = heading("4. Notice") + para("The club gives three months' notice of a new rate.");
  expect(await said(hire(withClause(0, "3 months", six), twice), hire(CLAUSES, twice))).toEqual([]);
  // The clause that changed never gave what the row gives.
  const other = withClause(0, "3 months", "Either side may end this hire by a letter that comes ten days before.");
  expect(await said(hire(withClause(0, "3 months", "Either side may end this hire by a letter that comes twenty days before.")), hire(other))).toEqual([]);
});
