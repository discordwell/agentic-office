// ao check on a row that a script put under a table's total, as it goes in at the table's end, and that the total does not count.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para, run } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

type Row = readonly string[];
const LOADS: readonly Row[] = [["Upper", "61", "44%"], ["Middle", "48", "35%"], ["Lower", "29", "21%"]];
const TOTAL: Row = ["Total", "138", "100%"];
const table = (rows: readonly Row[]): string => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/><w:gridCol/><w:gridCol/></w:tblGrid>${rows.map((r) => `<w:tr>${r.map((c) => `<w:tc><w:p>${run(c)}</w:p></w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`;
const wharves = (...rows: readonly Row[]): string => wordFile("Wharves.docx", `${para("What each wharf took in May.")}${table([["Wharf", "Loads", "Share"], ...rows])}${para("The barges ran on every day but one.")}`);
async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("names a row like the others that stands under the total", async () => {
  expect(await said(wharves(...LOADS, TOTAL, ["Quay", "12", "8%"]), wharves(...LOADS, TOTAL))).toEqual([
    expect.stringMatching(/\("Quay \| 12 \| 8%"\): the new row stands under the total "Total \| 138 \| 100%", which does not count it\. Put it above the total and have it count it, or say in your reply why it stands under it\.$/u),
  ]);
});

it("says nothing of a row that goes with the total, is held against it, or stands above it", async () => {
  const old = wharves(...LOADS, TOTAL);
  for (const row of [["Last May", "131", "100%"], ["Average", "46", "33%"], ["Limit for a day", "40", "29%"], ["Total for the year", "120", "87%"], ["For each of 30 skiffs", "5", "3%"], ["Option: the lower wharf at night", "12", "–"], ["No answer", "7", "–"], ["Barge, not counted", "9", "–"]]) expect(await said(wharves(...LOADS, TOTAL, row), old)).toEqual([]);
  // Its shares are another matter: with the new row they come to more than the whole.
  expect(await said(wharves(...LOADS, ["Quay", "12", "8%"], ["Total", "150", "100%"]), old)).toEqual([expect.stringContaining(`the shares under "Share" came to 100% and come to 108% now`)]);
});

it("does not add a new row over the total that says of itself that it is no part of it, and adds any other", async () => {
  const old = wharves(...LOADS, TOTAL);
  const apart: readonly Row[] = [["Subtotal, both by the bridge", "109", ""], ["of which at night", "12", ""], ["Quay (optional)", "12", ""], ["Barge, not counted", "12", ""]];
  for (const row of apart) expect(await said(wharves(LOADS[0] ?? [], LOADS[1] ?? [], row, LOADS[2] ?? [], TOTAL), old)).toEqual([]);
  expect(await said(wharves(...LOADS, ["Quay", "12", ""], TOTAL), old)).toEqual([expect.stringContaining('"138" was the sum of the rows above it and no longer is: they add up to 150')]);
  // A subtotal is no part of what is wrong either.
  expect(await said(wharves(["Upper", "65", "44%"], LOADS[1] ?? [], ["Subtotal", "113", ""], LOADS[2] ?? [], TOTAL), old)).toEqual([expect.stringContaining("they add up to 142")]);
});

it("does not take a row for a total that has another name now, and names one that kept it", async () => {
  const [old, more] = [wharves(...LOADS, TOTAL), ["Upper", "75", "44%"]];
  expect(await said(wharves(...LOADS, ["Average", "46", "33%"]), old)).toEqual([]);
  expect(await said(wharves(more, ...LOADS.slice(1), ["Barges in May, some at two wharves", "138", "100%"]), old)).toEqual([]);
  expect(await said(wharves(more, ...LOADS.slice(1), TOTAL), old)).toEqual([expect.stringContaining("they add up to 152")]);
});
