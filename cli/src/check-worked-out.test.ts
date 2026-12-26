// ao check on what a text works out in words from numbers of two kinds, from times and from days, once one of them was changed.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const file = (lines: readonly string[]): string => wordFile("Trip.docx", lines.map((l) => para(l)).join(""));
/** What `ao check` says of the words, "shows … now", without where they stand and what to do. */
async function said(now: readonly string[], old: readonly string[]): Promise<string[]> {
  const { text } = await runAo(["check", file(now), "--against", file(old)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ")).map((l) => l.replace(/^- .*?"\): /u, "").replace(/ Put right the one that is wrong,.*$/u, ""));
}
const changed = async (line: string, from: string, to: string): Promise<string[]> => said([line.replace(from, to)], [line]);

it("names a number that a rate no longer makes", async () => {
  const leaders = "We need one leader for every eight children, so 40 children need five leaders.";
  expect(await changed(leaders, "40", "56")).toEqual(['"five leaders" was 40 children at eight children to one leader, and 56 children at eight children to one leader is 7 leaders.']);
  // Five leaders are enough for 37 too.
  expect(await changed(leaders, "40", "37")).toEqual([]);
  expect(await changed("The ferry sails 24 miles at 12 miles an hour, so the crossing takes two hours.", "24", "36")).toEqual(['"two hours" was 24 miles at 12 miles an hour, and 36 miles at 12 miles an hour is 3 hours.']);
  expect(await said(["32 pupils sit in eight groups of four.", "Each group has 8 minutes, so the round takes 48 minutes."], ["32 pupils sit in eight groups of four.", "Each group has 6 minutes, so the round takes 48 minutes."])).toEqual([
    '"48 minutes" was eight groups with 6 minutes, and eight groups with 8 minutes is 64 minutes.',
  ]);
});

it("names an area, and what is left of a number", async () => {
  expect(await changed("The deck is 12 m long and 4 m wide, an area of 48 m².", "12 m", "15 m")).toEqual(['"48 m²" was 12 m by 4 m, and 15 m by 4 m is 60 m².']);
  expect(await changed("The loft holds 80. 65 places are booked, so 15 are left.", "65", "70")).toEqual(['"15" was 80 less 65, and 80 less 70 is 10.']);
  expect(await changed("The loft holds 80. 65 places are booked, and 9 boats are left on the quay.", "65", "70")).toEqual([]);
});

it("names a length of time that two times of the clock no longer make, in one sentence or over two", async () => {
  expect(await changed("The ferry leaves at 9:15 and arrives at 11:45, a crossing of two and a half hours.", "11:45", "12:15")).toEqual(['"two and a half hours" was the time from 9:15 to 11:45, and from 9:15 to 12:15 it is 3 hours.']);
  expect(await changed("The play starts at 7.30 pm. It runs for two hours and ends at 9.30 pm.", "9.30", "10")).toEqual(['"two hours" was the time from 7.30 pm to 9.30 pm, and from 7.30 pm to 10 pm it is 2.5 hours.']);
  expect(await changed("The play starts at 7.30 pm, and doors open half an hour before, at 7 pm.", "7.30", "8")).toEqual([expect.stringContaining('"half an hour before"')]);
});

it("names nights that two days in the line before no longer make, and an age", async () => {
  const trip = (back: string): string[] => [`We leave on Friday 4 June 2027 and come back on ${back}.`, "Four nights at the inn cost £320."];
  expect(await said(trip("Wednesday 9 June 2027"), trip("Tuesday 8 June 2027"))).toEqual(['"Four nights" was the time from 4 June 2027 to 8 June 2027, and from 4 June 2027 to 9 June 2027 it is 5 nights.']);
  expect(await changed("Tove Berg, born in 1987, turns 40 in 2027.", "1987", "1985")).toEqual(['"turns 40" was the years from 1987 to 2027, and from 1985 to 2027 it is 42 years.']);
});

it("names the days of a plan that counts from one day, once that day or one of them was moved", async () => {
  const plan = (day: string, second = "29 May 2027"): string[] => [`The quay is opened on ${day}.`, "Six weeks before (1 May 2027): book the band", `Two weeks before (${second}): order the food`, "One week before (5 June 2027): print the plan"];
  expect(await said(plan("19 June 2027"), plan("12 June 2027"))).toEqual(['"1 May 2027" was six weeks before 12 June 2027, and it is 7 weeks before 19 June 2027 now, not six weeks; 2 more days are off so.']);
  expect(await said(plan("12 June 2027", "22 May 2027"), plan("12 June 2027"))).toEqual(['"22 May 2027" was "29 May 2027", and it is 3 weeks before 12 June 2027 now, not two weeks.']);
});
