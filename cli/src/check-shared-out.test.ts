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

it("reads a figure that the text writes in short", async () => {
  const lines = await said(plan("£52k"), plan("£48k"));
  expect(lines).toEqual([expect.stringMatching(/the rows from it to "Paint" still add up to £48,000, where 2 places say "£52k" now\. Share out the new figure there/u)]);
  expect(await said(plan("£52k"), plan("£49k"))).toEqual([]);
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

it("names the table of who pays, whose total stayed where the costs and the text went on", async () => {
  const COSTS: readonly Row[] = [["Crane", "£4,000"], ["Berths", "£3,000"], ["Lamps", "£1,500"], ["Total", "£8,500"]];
  const PAID: readonly Row[] = [["Members", "£5,500"], ["The harbour fund", "£3,000"], ["Total", "£8,500"]];
  const plans = (costs: readonly Row[], paid: readonly Row[], total: string): string =>
    wordFile("Quay.docx", `${para("What the new quay costs.")}${table([["Part", "Cost"], ...costs])}${para("Who pays for it.")}${table([["From", "Amount"], ...paid])}${para(`The members are asked to agree to ${total} in April.`)}`);
  const was = plans(COSTS, PAID, "£8,500");
  const dearer = COSTS.map(([part = "", cost = ""]) => [part, cost.replace("1,500", "2,250").replace("8,500", "9,250")]);
  expect(await said(plans(dearer, PAID, "£9,250"), was)).toEqual([
    expect.stringMatching(/"Members \| £5,500"\): the rows from it to "The harbour fund" still add up to £8,500, where .* says "£9,250" now\. Share out the new figure there/u),
  ]);
  // Who pays went too, or the text alone gives another figure.
  const more = PAID.map(([from = "", amount = ""]) => [from, amount.replace("3,000", "3,750").replace("8,500", "9,250")]);
  expect(await said(plans(dearer, more, "£9,250"), was)).toEqual([]);
  expect(await said(plans(COSTS, PAID, "£9,250"), was)).toEqual([]);
});
