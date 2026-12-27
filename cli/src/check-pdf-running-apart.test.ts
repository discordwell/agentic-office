// A PDF whose footer or header read alike on its pages and was reworded on some of them only: ao check names the pages
// left behind. Page numbers that differ, words filled in after a line's own, and headers of new chapters are no slip.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const TEXT = ["The pump stands on a level bed of concrete.", "Check its seal each month and its oil each quarter.", "Keep a record of both in the book by the door."];
/** A page of text with a header and a footer; `n`: its own first words. */
const page = (n: number, head: string, foot: string): string[] => [
  words(72, 40, head),
  words(72, 100, `Part ${n}, for whoever looks after the pump`),
  ...TEXT.map((t, k) => words(72, 130 + 14 * k + n, t)),
  words(72, 760, foot),
];
const FOOT = (issue: number, n: number): string => `Pump handbook - Issue ${issue} - page ${n} of 4`;
const HEAD = "For the people of the pump house";
const four = (head: (n: number) => string, foot: (n: number) => string): Uint8Array => drawnPdf([1, 2, 3, 4].map((n) => page(n, head(n), foot(n))));

async function findings(now: Uint8Array, was = four(() => HEAD, (n) => FOOT(2, n))): Promise<string[]> {
  const { text } = await runAo(["check", written("Handbook, new.pdf", now), "--against", written("Handbook.pdf", was)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && /header|footer/u.test(l));
}

it("names the pages whose footer kept the old words where others got new ones", async () => {
  expect(await findings(four(() => HEAD, (n) => FOOT(n % 2 === 1 ? 3 : 2, n)))).toEqual([
    '- pages 2 and 4: the footer still reads "Pump handbook - Issue 2…", where on pages 1 and 3 it reads "Pump handbook - Issue 3…" now, and it was the same on all of them. Write it alike on every page.',
  ]);
});

it("leaves it where the pages with the new words stand in a row, as a part of their own does", async () => {
  expect(await findings(four(() => HEAD, (n) => FOOT(n > 2 ? 3 : 2, n)))).toEqual([
    expect.stringMatching(/^- pages 1 and 2: the footer still reads .* Write it alike on every page, unless pages 3 and 4 are a part with a footer of its own\.$/u),
  ]);
  expect(await findings(four(() => HEAD, (n) => FOOT(n === 4 ? 3 : 2, n)))).toEqual([expect.stringMatching(/ Write it alike on every page\.$/u)]);
});

it("says nothing where every page got the new words, where a line was filled in or stamped, or where chapters got headers of their own", async () => {
  expect(await findings(four(() => HEAD, (n) => FOOT(3, n)))).toEqual([]);
  expect(await findings(four((n) => (n === 2 ? `${HEAD}: Hesper` : HEAD), (n) => FOOT(2, n)))).toEqual([]);
  const stamped = drawnPdf([1, 2, 3, 4].map((n) => [...page(n, HEAD, FOOT(2, n)), ...(n === 1 ? [words(74, 40, "Received 4 May")] : [])]));
  expect(await findings(stamped)).toEqual([]);
  expect(await findings(four((n) => ["For the people of the pump house", "Seals", "Oil", "Records"][n - 1] ?? "", (n) => FOOT(2, n)))).toEqual([]);
});

it("says nothing of heads that differed by their capitals before", async () => {
  const heads = (n: number): string => (n === 3 ? "6.1 Dues of The Slip" : "6.1 Dues of the slip");
  expect(await findings(four(heads, (n) => FOOT(3, n)), four(heads, (n) => FOOT(2, n)))).toEqual([]);
});

it("says nothing of a file that its own program set anew, where a table's first line stands at the head of its pages", async () => {
  const table = (n: number, first: string, down: number): string[] => [words(72, 40, first), ...TEXT.map((t, k) => words(72, down + 14 * k, `${t} ${n}`)), words(72, 760, `${n} of 4`)];
  const set = (firsts: readonly string[], down: number): Uint8Array => drawnPdf(firsts.map((f, k) => table(k + 1, f, down)));
  const DRY = "Kept dry: no";
  expect(await findings(set([DRY, "Kept dry: yes", DRY, DRY], 144), set([DRY, DRY, DRY, DRY], 130))).toEqual([]);
  expect(await findings(set([DRY, "Kept dry: yes", DRY, DRY], 130), set([DRY, DRY, DRY, DRY], 130))).toEqual([expect.stringContaining('the header still reads "Kept dry: no"')]);
});
