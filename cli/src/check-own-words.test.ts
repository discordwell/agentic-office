// ao check on a sentence that contradicts itself since one of its figures or days was changed and the others stayed.
import { afterEach, expect, it } from "vitest";
import { isSure } from "./check/turn-end.ts";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** What the check says of `now` where the file said `was`, a line of a text on a quay. */
async function said(was: string, now: string): Promise<string[]> {
  const file = (line: string): string => wordFile("Quay.docx", `${para("What the quay did in the year, for those who row from it.")}${para(line)}${para("Tea is on the slipway.")}`);
  const { text } = await runAo(["check", file(now), "--against", file(was)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const line = (words: string) => [expect.stringContaining(`: ${words}. Put right the one that is wrong, or, if these figures were given so, leave them and name this in your reply.`)];

it("names a share that is not the change between its two figures any more", async () => {
  const was = "Fees rose by 12% from £100,000 to £112,000 in the year.";
  expect(await said(was, "Fees rose by 12% from £100,000 to £120,000 in the year.")).toEqual(line(`"12%" was the change from £100,000 to £112,000, and the change from £100,000 to £120,000 is 20%`));
  expect(await said(was, "Fees rose by 20% from £100,000 to £120,000 in the year.")).toEqual([]);
  expect(await said(was, "Fees rose by about 12% from £100,000 to £112,400 in the year.")).toEqual([]);
  // Nobody can have meant a sentence that contradicts itself.
  expect(["untrue said a 5", "untrue made a 9"].every((key) => isSure({ key, rank: 1 }))).toBe(true);
  // It was not so before, or no word speaks of a change.
  expect(await said("Fees rose by 15% from £100,000 to £112,000 in the year.", "Fees rose by 15% from £100,000 to £120,000 in the year.")).toEqual([]);
  expect(await said("Of £100,000 and £112,000 in hand, 12% is for paint.", "Of £100,000 and £120,000 in hand, 12% is for paint.")).toEqual([]);
});

it("names a sum, a difference and a product of a sentence that do not come out any more", async () => {
  expect(await said("We paid £320 for rope, £450 for oars and £230 for paint, £1,000 in all.", "We paid £320 for rope, £510 for oars and £230 for paint, £1,000 in all.")).toEqual(line(`"£1,000" was £320, £450 and £230 together, and £320, £510 and £230 together make £1,060`));
  expect(await said("The crane cost £4,650, up £450 from £4,200.", "The crane cost £4,900, up £450 from £4,200.")).toEqual(line(`"£450" was the difference between £4,650 and £4,200, and the difference between £4,900 and £4,200 is £700`));
  expect(await said("The deposit is 20% of the price of £4,500, which makes £900.", "The deposit is 20% of the price of £5,000, which makes £900.")).toEqual(line(`"£900" was 20% of £4,500, and 20% of £5,000 makes £1,000`));
  expect(await said("We paid £320 for rope and £450 for oars, £770 in all.", "We paid £320 for rope and £510 for oars, £830 in all.")).toEqual([]);
});

it("names a stretch of time that is not the one between its two days any more", async () => {
  const was = "The boat house is let for 14 nights, from 3 June to 17 June 2027.";
  expect(await said(was, "The boat house is let for 14 nights, from 3 June to 19 June 2027.")).toEqual(line(`"14 nights" was the time from 3 June to 17 June 2027, and from 3 June to 19 June 2027 it is 16 nights`));
  expect(await said(was, "The boat house is let for 16 nights, from 3 June to 19 June 2027.")).toEqual([]);
  expect(await said("Closed for two weeks, 1–12 March 2027.", "Closed for two weeks, 1–19 March 2027.")).toEqual(line(`"two weeks" was the time from 1 March 2027 to 12 March 2027, and from 1 March 2027 to 19 March 2027 it is 3 weeks`));
  const lease = (years: string, end: string): string => `The lease is for a term of ${years} years, ending on ${end}, and starts on 1 April 2027.`;
  expect(await said(lease("3", "31 March 2030"), lease("5", "31 March 2030"))).toEqual(line(`"5 years" was "3 years", and from 1 April 2027 to 31 March 2030 it is 3 years`));
  expect(await said(lease("3", "31 March 2030"), lease("5", "31 March 2032"))).toEqual([]);
  // With the last day or without it, and to the Friday: people count in each of these ways.
  expect(await said("Closed for two weeks, 1–12 March 2027.", "Closed for two weeks, 1–14 March 2027.")).toEqual([]);
  expect(await said("Closed for 10 working days from 1 March 2027 to 12 March 2027.", "Closed for 10 working days from 8 March 2027 to 19 March 2027.")).toEqual([]);
});
