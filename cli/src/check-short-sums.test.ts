// ao check on sums that a file writes in short, "£1.5m": they are held to one another as those written out are, but for
// what the rounding of each may make.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { para, run } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const table = (rows: readonly (readonly string[])[]): string => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid>${rows.map((r) => `<w:tr>${r.map((c) => `<w:tc><w:p>${run(c)}</w:p></w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`;
const quay = (...texts: readonly string[]): string => wordFile("Quay.docx", texts.map((t) => para(t)).join(""));
async function findings(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it.each([
  ["It is paid in 3 parts of £1.5m each, £4.5m together.", "It is paid in 3 parts of £1.8m each, £4.5m together.", '"£4.5m" was 3 times £1.5m, and 3 times £1.8m makes £5.4m.'],
  ["The first year takes £1.2m and the second £3.3m, £4.5m in both.", "The first year takes £1.5m and the second £3.3m, £4.5m in both.", '"£4.5m" was £1.2m and £3.3m together, and £1.5m and £3.3m together make £4.8m.'],
  ["That leaves £0.5m of the £5m once the £4.5m is spent.", "That leaves £0.8m of the £5m once the £4.5m is spent.", "£0.8m and £4.5m together make £5.3m."],
  ["That is £0.2m a month, £2.4m a year.", "That is £0.3m a month, £2.4m a year.", "£0.3m a month is £3.6m a year."],
])("names a sentence whose sums in short no longer make each other: %s", async (was, now, said) => {
  expect(await findings(quay(now), quay(was))).toEqual([expect.stringContaining(said)]);
});

it("leaves alone what their rounding may make", async () => {
  // £1.24m and £2.44m are £3.68m.
  const [was, now] = ["The jetty takes £1.2m and the slip £2.4m, £3.6m in both.", "The jetty takes £1.2m and the slip £2.4m, £3.7m in both."];
  expect(await findings(quay(now), quay(was))).toEqual([]);
  expect(await findings(quay("It is paid in 3 parts of £1.6m each, £4.9m together."), quay("It is paid in 3 parts of £1.5m each, £4.5m together."))).toEqual([]);
});

it("holds a sentence to the row that it names, and one that says by how much another is more to the difference of the two", async () => {
  const plan = (jetty: string): string =>
    wordFile("Quay.docx", `${para("The Jetty costs £1.2m and is built first.")}${table([["Part", "Cost"], ["Jetty", jetty], ["Slip", "£2.4m"], ["Lamps", "£0.9m"]])}${para("The Slip costs £1.2m more than the Jetty.")}`);
  expect(await findings(plan("£1.4m"), plan("£1.2m"))).toEqual([expect.stringMatching(/The Jetty costs £1\.2m and is built first\..*"£1\.2m" was the figure of "Jetty" in a table, under "Cost", which says "£1\.4m" now/u), expect.stringMatching(/The Slip costs £1\.2m more than the Jetty\..*"£1\.2m" was the difference of "Slip" and "Jetty", £2\.4m and £1\.2m, which are £2\.4m and £1\.4m now: that is £1\.0m\./u)]);
});

it("takes no average for the sum of its rows, and writes a sum with the point that the figures have", async () => {
  const loads = (head: string, ...n: readonly number[]): string => {
    const s = new XSheet("Loads");
    for (const [k, row] of [["Barge", head], ...["Heron", "Tern", "Teal", "Total"].map((name, i) => [name, n[i] ?? 0]), ["Least", 1.513]].entries()) s.line(k + 1, 1, row.map((v) => ({ v })));
    return bookFile("Loads.xlsx", [s]);
  };
  const sums = async (now: string): Promise<string[]> => (await findings(now, loads("Loads", 19.9, 23.5, 44.6, 88))).filter((l) => l.includes("the sum of the rows"));
  expect(await sums(loads("Average load", 26.89, 20.01667, 15.16154, 20.21034))).toEqual([]);
  expect(await sums(loads("Loads", 26.89, 20.01667, 15.16154, 20.21034))).toEqual([expect.stringContaining("they add up to 62.07.")]);
});
