// ao check on what the pages of a PDF say of one another once a script drew it anew: a total beside its rows, a half of
// an amount, a count of names, an amount told in words over the table; and a new table's total and new words with a slip,
// as in a text. Silent where a black box withholds a figure, a
// row or a name, and where all fits.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

type Line = string | readonly [label: string, amount: string];
/** A page of these lines, an amount in a column of its own; `boxes`: black ones, each by its line and where it begins. */
const page = (lines: readonly Line[], boxes: readonly (readonly [line: number, x: number])[] = []): string[] => [
  words(72, 60, "The boats", "B 20"),
  ...lines.flatMap((l, k) => (typeof l === "string" ? [words(72, 110 + 24 * k, l)] : [words(72, 110 + 24 * k, l[0]), words(320, 110 + 24 * k, l[1])]).filter((t) => t !== "")),
  ...boxes.map(([k, x]) => `0 g ${x} ${792 - 114 - 24 * k} 60 14 re f`),
];
async function said(was: readonly Line[], is: readonly Line[], boxes: readonly (readonly [line: number, x: number])[] = []): Promise<string[]> {
  const old = written("Refit.pdf", drawnPdf([page(was)]));
  const now = written("Refit, anew.pdf", drawnPdf([page(is, boxes)]));
  return (await runAo(["check", now, "--against", old], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- "));
}
const GIVEN = "Put right the one that is wrong, or, if these figures were given so, leave them and name this in your reply.";
const costs = (rope: string, total: string, told: string): Line[] => [["Item", "Cost"], ["Tar", "£450"], ["Rope", rope], ["Paint", "£1,200"], ["Total", total], `The refit costs ${told} in all, and it is paid from the dues.`];

it("names a total and an amount in words that the rows no longer make", async () => {
  expect(await said(costs("£250", "£1,900", "£1,900"), costs("£300", "£1,900", "£1,950"))).toEqual([`- page 1 ("Total | £1,900"): "£1,900" was the sum of the rows above it and no longer is: they add up to £1,950. ${GIVEN}`]);
  expect(await said(costs("£250", "£1,900", "£1,900"), costs("£300", "£1,950", "£1,900"))).toEqual([expect.stringMatching(/^- page 1 \("The refit costs £1,900 in all.*"£1,900" was what the rows under "Cost" came to, and they come to £1,950 now\./u)]);
  expect(await said(costs("£250", "£1,900", "£1,900"), costs("£300", "£1,950", "£1,950"))).toEqual([]);
});

it("takes a discount or a grant that stands over the total without a minus off the rows, and names a total that has it neither way", async () => {
  const refit = (total: string, ...off: Line[]): Line[] => [["Item", "Cost"], ["Tar", "£450"], ["Rope", "£250"], ["Paint", "£1,200"], ...off, ["Total", total], "The refit costs £1,900 in all, and it is paid from the dues."];
  expect(await said(refit("£1,900"), refit("£1,710", ["Discount, 10 %", "£190"]))).toEqual([]);
  expect(await said(refit("£1,900"), refit("£1,400", ["Less grant from the town", "£500"]))).toEqual([]);
  expect(await said(refit("£1,900"), refit("£1,500", ["Less grant from the town", "£500"]))).toContainEqual(expect.stringContaining('("Total | £1,500"): "£1,500" was the sum of the rows above it and no longer is'));
  // A cost that is called so is one more.
  expect(await said(refit("£1,900"), refit("£2,100", ["Paid help", "£200"]))).toEqual([expect.stringContaining('"£1,900" was what the rows under "Cost" came to, and they come to £2,100 now.')]);
});

it("names a half and a count that a sentence no longer has", async () => {
  expect(await said(["The refit costs £1,900, and the club pays half of it, £950."], ["The refit costs £2,100, and the club pays half of it, £950."])).toEqual([expect.stringContaining('"half" was said of £1,900 and £950, and it is not so of £2,100 and £950.')]);
  expect(await said(["Three boats go: the Gig, the Punt and the Barge."], ["Three boats go: the Gig, the Punt, the Skiff and the Barge."])).toEqual([expect.stringContaining('"Three" was the number of what is named after it, and 4 are named now.')]);
});

it("names a total of a new table that its rows do not make, and a slip in the new words", async () => {
  const dues = (total: string): Line[] => ["The dues of the boats follow, and they are paid by the end of May.", ["Boat", "Dues"], ["Gig", "£400"], ["Punt", "£250"], ["Barge", "£350"], ["Total", total]];
  const was = dues("").slice(0, 1);
  expect(await said(was, dues("£1,100"))).toEqual([expect.stringMatching(/^- page 1 \("Total \| £1,100"\): "£1,100" is not the sum of the rows above it, which come to £1,000\./u)]);
  expect(await said(was, dues("£1,000"))).toEqual([]);
  expect(await said(["The paint dries for a day."], ["The paint dries for a day before the the boats go out."])).toEqual([expect.stringContaining('a word or a mark twice or an empty place: "day before the the boats go out.')]);
  expect(await said(["The paint dries for a day."], ["The paint dries for a day, and a oar is lent."])).toEqual([expect.stringContaining('(needs "an")')]);
});

it("takes the total of all under a part of a table for that table's, whose heads may be years", async () => {
  const [all, part] = [[["Boat", "2031"], ["Gig", "£400"], ["Punt", "£250"], ["Barge", "£350"], ["Skiff", "£120"], ["Total", "£1,120"]] as const, [["Largest", "Dues"], ["Gig", "£400"], ["Barge", "£350"], ["Punt", "£250"]] as const];
  const shown = (total: string): Line[] => [...all, "Most of it came from three boats, as the list under this line shows.", ...part, ["Total of all boats", total]];
  expect(await said([...all], shown("£1,120"))).toEqual([]);
  expect(await said([...all], shown("£1,200"))).toEqual([expect.stringMatching(/"£1,200" is not the sum of the rows above it, which come to £1,000\./u)]);
});

it("says nothing of what a black box withholds", async () => {
  const all = costs("£250", "£1,900", "£1,900");
  expect(await said(all, costs("", "£1,900", "£1,900"), [[2, 318]])).toEqual([]);
  expect(await said(all, all.map((l, k) => (k === 2 ? ["", ""] as const : l)), [[2, 72], [2, 318]])).toEqual([]);
  expect(await said(["Three boats go: the Gig, the Punt and the Barge."], ["Three boats go: the Gig, and the Barge."], [[0, 480]])).toEqual([]);
});
