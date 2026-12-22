// Amounts a script set after their words with a run of spaces: in letters of many widths they stand out of line, which
// ao check names. A column that agrees at one end, or at its points, is well.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const COSTS = [
  ["Flights (not refundable)", "1,280.00", 12],
  ["Hotel, less the refund", "2,140.00", 16],
  ["Costs in all", "3,420.00", 24],
  ["Less the excess, twice", "-300.00", 15],
] as const;
const PAGE = [words(72, 60, "Policy schedule", "B 20"), words(72, 90, "Cover runs from 1 October 2031 to 30 September 2032.")];
/** Helvetica's width of a figure, a point and a minus at 10 points, summed. */
const wide = (s: string): number => [...s].reduce((n, c) => n + (/\d/u.test(c) ? 5.56 : c === "-" ? 3.33 : 2.78), 0);

async function said(lines: readonly string[]): Promise<string[]> {
  const old = written("Schedule.pdf", drawnPdf([PAGE]));
  const now = written("Schedule with the claim.pdf", drawnPdf([[...PAGE, ...lines]]));
  return (await runAo(["check", now, "--against", old], {})).text.split("\n").filter((l) => l.includes("out of line"));
}

it("names amounts that a run of spaces sets out of line, and no column that agrees", async () => {
  expect(await said(COSTS.map(([label, sum, n], k) => words(72, 130 + 14 * k, label + " ".repeat(n) + sum)))).toEqual([
    expect.stringMatching(/page 1.*the amounts beside "Flights \(not refundable\)", .* and 1 more stand out of line/u),
  ]);
  const column = (x: (sum: string) => number): string[] =>
    COSTS.flatMap(([label, sum], k) => [words(72, 130 + 14 * k, label), words(x(sum), 130 + 14 * k, sum)]);
  expect(await said(column((sum) => 300 - wide(sum)))).toEqual([]);
  expect(await said(column(() => 250))).toEqual([]);
});
