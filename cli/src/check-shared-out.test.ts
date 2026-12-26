// ao check on a table that shares out a figure, what a grant is spent on, and still adds up to the old one since the
// text gives another.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para, run } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

type Row = readonly string[];
const PARTS: readonly Row[] = [["Roof", "50%", "£24,000"], ["Heating", "30%", "£14,400"], ["Paint", "20%", "£9,600"]];
const table = (rows: readonly Row[]): string => `<w:tbl><w:tblPr/><w:tblGrid>${"<w:gridCol/>".repeat(rows[0]?.length ?? 0)}</w:tblGrid>${rows.map((r) => `<w:tr>${r.map((c) => `<w:tc><w:p>${run(c)}</w:p></w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`;

/** The plan for a hall: what the grant is, said once or twice, and the parts it goes to. */
function plan(grant: string, rows: readonly Row[] = PARTS, again = grant, head: Row = ["Part", "Share", "Amount"]): string {
  return wordFile("Hall.docx", `${para(`The council gives the hall a grant of ${grant} for this year.`)}${table([head.slice(0, rows[0]?.length ?? 0), ...rows])}${para(`Of the ${again} nothing may be kept back for the next year.`)}`);
}
async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("add up to"));
}
const LINE = expect.stringMatching(/"Roof \| (?:50% \| )?£24,000"\): the rows from it to "Paint" still add up to £48,000, where 2 places say "£52,000" now\. Share out the new figure there, or, if the rows are to stay as they are, name this in your reply\.$/u);

it("names a table that still adds up to the figure of before", async () => {
  expect(await said(plan("£52,000"), plan("£48,000"))).toEqual([LINE]);
  const amounts = PARTS.map(([part = "", , amount = ""]) => [part, amount]);
  expect(await said(plan("£52,000", amounts), plan("£48,000", amounts))).toEqual([LINE]);
});

it("names none whose rows went with the figure, add up to another, or that nothing proves to share it out", async () => {
  const anew: Row[] = [["Roof", "50%", "£26,000"], ["Heating", "30%", "£15,600"], ["Paint", "20%", "£10,400"]];
  expect(await said(plan("£52,000", anew), plan("£48,000"))).toEqual([]);
  expect(await said(plan("£52,000"), plan("£49,000"))).toEqual([]);
  expect(await said(plan("£48,000"), plan("£48,000"))).toEqual([]);
  // One place alone changed, and the table names no shares: its rows may be of something else.
  const amounts = PARTS.map(([part = "", , amount = ""]) => [part, amount]);
  expect(await said(plan("£52,000", amounts, "£48,000"), plan("£48,000", amounts))).toEqual([]);
});
