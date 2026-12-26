// ao check on two things of a sentence that go in step, once one of them was changed alone: a limit from below and from
// above, ranges that follow each other, turns, dates and how far they are apart, parts and their whole.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const MEND = "Put right the one that is wrong, or, if these figures were given so, leave them and name this in your reply.";
const word = (text: string): string => wordFile("Quay.docx", para("What the quay asks of its boats.") + para(text));
async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", word(now), "--against", word(old)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ")).map((l) => l.replace(/^- the text \(".*?"\): /u, "").replace(` ${MEND}`, ""));
}

it.each<[old: string, now: string, words: string]>([
  ["Boats up to 6 m pay £80, boats over 6 m pay £120.", "Boats up to 7 m pay £80, boats over 6 m pay £120.", `"over 6 m" was the limit that "up to 6 m" gave, and that is "up to 7 m" now.`],
  ["Those under 18 pay £20 and those of 18 and over £45.", "Those under 16 pay £20 and those of 18 and over £45.", `"18 and over" was the limit that "under 18" gave, and that is "under 16" now.`],
  ["Boats 1–6 row on Monday, 7–12 on Friday.", "Boats 1–8 row on Monday, 7–12 on Friday.", `"7–12" was the range that followed on "1–6", and that is "1–8" now.`],
  ["Boats 1–6 row on Monday, 7–12 on Friday.", "Boats 1–6 row on Monday, 9–12 on Friday.", `"1–6" was the range that "7–12" followed on, and that is "9–12" now.`],
  ["Ines has the key until 30 June 2027 and Tove from 1 July 2027.", "Ines has the key until 31 July 2027 and Tove from 1 July 2027.", `"1 July 2027" was next to 30 June 2027, and that is 31 July 2027 now.`],
  ["The race is on 28 May 2027 and the supper the day after, 29 May 2027.", "The race is on 4 June 2027 and the supper the day after, 29 May 2027.", `"the day after" was said of 28 May 2027 and 29 May 2027, and 4 June 2027 and 29 May 2027 are 6 days apart.`],
  ["Of the 40 boats, 25 are let and 15 are free.", "Of the 42 boats, 25 are let and 15 are free.", `"42" was "40", and 25 and 15 make 40.`],
  ["Of the 40 boats, 25 are let and 15 are free.", "Of the 40 boats, 28 are let and 15 are free.", `"40" was 25 and 15 together, and 28 and 15 make 43.`],
  ["A quarter of the 40 boats, 10, lie on land.", "A quarter of the 48 boats, 10, lie on land.", `"10" was a quarter of the 40, and a quarter of the 48 is 12.`],
  ["Dues are paid in four parts of £30, £120 in all.", "Dues are paid in four parts of £35, £120 in all.", `"£120" was four parts of £30, and four parts of £35 is £140.`],
  ["The quay is shut from 13 April to 16 April 2027.", "The quay is shut from 20 April to 16 April 2027.", `"20 April to 16 April 2027" was "13 April to 16 April 2027", and ends before it begins.`],
  ["The quay is shut 13–16 April 2027 for tar.", "The quay is shut 20–16 April 2027 for tar.", `"20–16 April 2027" was "13–16 April 2027", and ends before it begins.`],
  ["The quay is open Monday to Friday, five days a week.", "The quay is open Monday to Saturday, five days a week.", `"five days" was Monday to Friday, and Monday to Saturday is 6 days.`],
  ["The loft opens at 7 pm, half an hour before the talk at 7.30 pm.", "The loft opens at 7 pm, half an hour before the talk at 8 pm.", `"half an hour before" was said of 7 pm and 7.30 pm, and 7 pm and 8 pm are 60 minutes apart.`],
  ["Both Ines Ode and Tove Berg have a key.", "Both Ines Ode, Tove Berg and Marta Lind have a key.", `"Both" was said of two, and 3 are named after it now.`],
  ["In the second quarter (April to June) 14 boats were out.", "In the third quarter (April to June) 14 boats were out.", `"third quarter" was "second quarter", and April to June is the second quarter.`],
  ["In the first quarter (April to June) 14 boats were out.", "In the first quarter (July to September) 14 boats were out.", `"first quarter" was April to June, and July to September is the second quarter.`],
  ["Dues rose in three years (2024, 2025 and 2026).", "Dues rose in three years (2023, 2024, 2025 and 2026).", `"three" was the number of what is named beside it, and 4 are named there now.`],
  ["Enclosed (2): the form, the list of dues", "Enclosed (2): the form, the list of dues, the map", `"2" was the number of what is named beside it, and 3 are named there now.`],
  ["Tove has rowed since 2004, that is for 23 years.", "Tove has rowed since 2010, that is for 23 years.", `"23 years" was the time since 2004, and since 2010 it is 17 years.`],
  ["Dues are £50 a year (£25 for each half-year).", "Dues are £60 a year (£25 for each half-year).", `"£25 for each half-year" was £50 a year, and £60 a year is £30 for each half-year.`],
])("names what no longer goes in step: %s", async (old, now, words) => {
  expect(await said(now, old)).toEqual([words]);
});

it.each<[old: string, now: string]>([
  ["Boats up to 6 m pay £80, boats over 6 m pay £120.", "Boats up to 7 m pay £80, boats over 7 m pay £120."],
  ["Boats up to 6 m pay £80, boats over 9 m pay £120.", "Boats up to 7 m pay £80, boats over 9 m pay £120."],
  ["Boats 1–6 row on Monday, 7–12 on Friday.", "Boats 1–8 row on Monday, 9–12 on Friday."],
  ["Boats 1–6 row on Monday, 9–12 on Friday.", "Boats 1–5 row on Monday, 9–12 on Friday."],
  ["In the first quarter (April to June) 14 boats were out.", "In the second quarter (July to September) 14 boats were out."],
  ["Tove has rowed since 2004, that is for 23 years.", "Tove has rowed since 2004, that is for 24 years."],
  ["We have 12 boats (4 gigs and 8 skiffs).", "We have 12 boats (3 gigs, 8 skiffs and a punt)."],
  ["Both the Gig and the Punt are let.", "Both the Gig and the Skiff are let."],
  ["The quay is open Monday to Friday, five days after the fair.", "The quay is open Monday to Saturday, five days after the fair."],
  ["Shut 28 December to 3 January 2028.", "Shut 29 December to 3 January 2028."],
  ["As the club agreed on 2 February 2027, the quay is shut from 3 May to 28 May 2027.", "As the club agreed on 2 February 2028, the quay is shut from 3 May to 28 May 2027."],
  ["Of the 40 boats, 25 are let and 12 are free.", "Of the 42 boats, 25 are let and 12 are free."],
  ["Sheet 4 | of the 6 | 2", "Sheet 5 | of the 6 | 2"],
])("says nothing of what stays in step, or never was: %s", async (old, now) => {
  expect(await said(now, old)).toEqual([]);
});
