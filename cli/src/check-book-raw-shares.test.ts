// ao check on shares that a change wrote without a number format, which show as bare fractions.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const BOLD = { font: { bold: true } };
const PERCENT = { numFmt: "0.0%" };
/** Sheet "Answers", and with `told` a second one with how many of 61 answered what, each block of it `[heading, shares, format]`. */
function survey(...told: readonly (readonly [string, readonly number[], boolean])[]): string {
  const s = new XSheet("Answers");
  s.line(1, 1, ["Boat", "Answer"].map((v) => ({ v, s: BOLD })));
  ["Tern", "Heron", "Alder"].forEach((v, k) => s.line(k + 2, 1, [{ v }, { v: k % 2 === 0 ? "Yes" : "No" }]));
  if (told.length === 0) return bookFile("Survey.xlsx", [s]);
  const t = new XSheet("What they said");
  told.forEach(([heading, shares, isPercent], b) => {
    const top = 1 + b * 6;
    t.line(top, 1, ["Answer", heading].map((v) => ({ v, s: BOLD })));
    shares.forEach((v, k) => t.line(top + 1 + k, 1, [{ v: ["Yes", "No", "Maybe"][k] ?? "" }, { v, ...(isPercent ? { s: PERCENT } : {}) }]));
  });
  return bookFile("Survey.xlsx", [s, t]);
}
async function said(now: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", survey()], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && /bare fraction/u.test(l));
}
const THIRDS = [27 / 61, 20 / 61, 14 / 61];

it("names shares that show as bare fractions, by their heading or by the same one over percents", async () => {
  expect(await said(survey(["Share of 61", THIRDS, false]))).toEqual([
    '- sheet "What they said", B2 to B4: shares with no number format show as bare fractions under "Share of 61": 0.442622951. Give them a percent format, 0.0%.',
  ]);
  expect(await said(survey(["Of 61 boats", THIRDS, false], ["Of 40 boats", [0.5125, 0.2625, 0.225], true]))).toEqual([expect.stringContaining('B2 to B4: shares with no number format show as bare fractions under "Of 61 boats"')]);
});

it("says nothing of a fraction that its column's others show as fractions too, though some cells there have a percent format", async () => {
  const LOAD = [0.7, 0.35, 0.1];
  expect(await said(survey(["Hour 1", LOAD, false], ["Hour 2", [0.530511, 0.2, 0.9], false], ["Hour 3", [0.5, 1, 0.25], true]))).toEqual([]);
  expect(await said(survey(["Hour 2", [0.530511, 0.2, 0.9], false], ["Hour 3", [0.5, 1, 0.25], true]))).toEqual([expect.stringContaining('B2: a share with no number format shows as a bare fraction under "Hour 2": 0.530511')]);
});

it("says nothing of shares in a percent format, of percents as people say them, or of what is no share", async () => {
  expect(await said(survey(["Share of 61", THIRDS, true]))).toEqual([]);
  expect(await said(survey(["Share, %", THIRDS.map((x) => x * 100), false]))).toEqual([]);
  // Less than one of a hundred, as a laboratory writes it.
  expect(await said(survey(["Salt, %", [0.4426230, 0.3278689, 0.2295082], false]))).toEqual([]);
  expect(await said(survey(["Depth, m", THIRDS, false]))).toEqual([]);
});
