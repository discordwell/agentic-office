// ao check on a sentence that says one thing in two forms, "twenty (20) days", since one of the two was changed alone.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** What the check says of a line of the rules of a quay that read `was` and reads `now`. */
async function said(was: string, now: string): Promise<string[]> {
  const file = (line: string): string => wordFile("Quay.docx", `${para("What those who row from the quay should know of it.")}${para(line)}${para("Tea is on the slipway.")}`);
  const { text } = await runAo(["check", file(now), "--against", file(was)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it.each<[was: string, now: string, said: string]>([
  ["Either side may end this with twenty (20) days' notice.", "Either side may end this with twenty (45) days' notice.", `"twenty" was "20" in words, and "45" stands beside it now`],
  ["The fee is £450 (four hundred and fifty pounds) a year.", "The fee is £450 (five hundred pounds) a year.", `"£450" was "four hundred and fifty" in figures, and "five hundred" stands beside it now`],
  ["The path is 5 km (3.1 miles) long.", "The path is 8 km (3.1 miles) long.", `"3.1 miles" was 5 km, and 8 km is 5 miles`],
  ["The shed stands at 12 °C (54 °F).", "The shed stands at 15 °C (54 °F).", `"54 °F" was 12 °C, and 15 °C is 59 °F`],
  ["The deposit is £900 (£1,080 with VAT).", "The deposit is £1,000 (£1,080 with VAT).", `"£1,080" was £900 with its tax, and at the same rate £1,000 with it is £1,200`],
  ["We meet at 15:00 CET (14:00 GMT).", "We meet at 16:00 CET (14:00 GMT).", `"14:00 GMT" was 15:00 CET, and 16:00 CET is 15:00 GMT`],
  ["The call is at 9 am ET / 2 pm GMT.", "The call is at 11 am ET / 2 pm GMT.", `"2 pm GMT" was 9 am ET, and 11 am ET is 4 pm GMT`],
  ["Pay £25 a month, £300 a year.", "Pay £30 a month, £300 a year.", `"£300 a year" was £25 a month, and £30 a month is £360 a year`],
  ["Eight of the 20 members came, 40%.", "Nine of the 20 members came, 40%.", `"40%" was eight of the 20, and nine of the 20 is 45%`],
  ["Of the berths 60% are let and the other 40% stand empty.", "Of the berths 65% are let and the other 40% stand empty.", `"40%" was the rest beside 60%, and beside 65% the rest is 35%`],
  ["Members pay £25 a month. That is £300 a year.", "Members pay £30 a month. That is £300 a year.", `"£300 a year" was £25 a month, and £30 a month is £360 a year`],
  ["The talk runs from 7.30 pm to 9 pm (90 minutes).", "The talk runs from 7.30 pm to 9.30 pm (90 minutes).", `"90 minutes" was the time from 7.30 pm to 9 pm, and 7.30 pm to 9.30 pm is 120 minutes`],
  ["The quay was built in 1987 and is 40 years old in 2027.", "The quay was built in 1977 and is 40 years old in 2027.", `"40 years" was the years from 1987 to 2027, and from 1977 to 2027 it is 50 years`],
  ["Half of the fee, £225 of £450, is due in May.", "Half of the fee, £225 of £500, is due in May.", `"Half" was said of £225 and £450, and it is not so of £225 and £500`],
  ["The first half of the fee, £225 of £450, is due in May.", "The first half of the fee, £225 of £500, is due in May.", `"half" was said of £225 and £450, and it is not so of £225 and £500`],
  ["The tank holds 6 gallons (23 litres).", "The tank holds 8 gallons (23 litres).", `"23 litres" was 6 gallons, and 8 gallons is 30 litres`],
  ["The ferry was off for 44 minutes, from 08:12 to 08:56.", "The ferry was off for 44 minutes, from 09:12 to 08:56.", `"44 minutes" was the time from 08:12 to 08:56, and 09:12 to 08:56 is not 44 minutes`],
  ["Rope costs twice what it did, £40 against £20.", "Rope costs twice what it did, £50 against £20.", `"twice" was said of £40 and £20, and it is not so of £50 and £20`],
  ["The hall holds 120 people, 15 rows of 8.", "The hall holds 120 people, 12 rows of 8.", `"120" was 15 rows of 8, and 12 rows of 8 is 96`],
  ["The hall holds 120 people, 15 rows of 8.", "The hall holds 135 people, 15 rows of 8.", `"135" was "120", and 15 rows of 8 is 120`],
  ["The class is for 8 to 12 rowers.", "The class is for 14 to 12 rowers.", `"14 to 12" was "8 to 12", and ends below where it begins`],
  ["The beds are 3–5 m long.", "The beds are 6–5 m long.", `"6–5" was "3–5", and ends below where it begins`],
  ["A key costs between £20 and £40.", "A key costs between £50 and £40.", `"£50 and £40" was "£20 and £40", and ends below where it begins`],
  ["Three boats go out: Skiff, Gig and Punt.", "Three boats go out: Skiff, Gig, Barge and Punt.", `"Three" was the number of what is named after it, and 4 are named now`],
])("names the one that stayed: %s", async (was, now, words) => {
  expect(await said(was, now)).toEqual([expect.stringContaining(`: ${words}. Put right the one that is wrong, or, if these figures were given so, leave them and name this in your reply.`)]);
});

it.each<[was: string, now: string]>([
  ["Either side may end this with twenty (20) days' notice.", "Either side may end this with forty-five (45) days' notice."],
  ["The path is 5 km (3.1 miles) long.", "The path is 8 km (about 5 miles) long."],
  ["The path is 100 km (62 miles) long.", "The path is 96 km (60 miles) long."],
  ["The deposit is £900 (£1,080 with VAT).", "The deposit is £1,000 (£1,200 with VAT)."],
  ["The talk runs from 7.30 pm to 9 pm (90 minutes).", "The talk runs from 7.30 pm to 9.30 pm (2 hours)."],
  ["Half-day hire is £20 and a full day £40.", "Half-day hire is £25 and a full day £40."],
  ["Members pay twice a year, £20 in May and £40 in October.", "Members pay twice a year, £25 in May and £40 in October."],
  ["Half of the members paid £20 and the rest £40.", "Half of the members paid £25 and the rest £40."],
  ["The first half brought £200 and the second £400.", "The first half brought £250 and the second £400."],
  ["The class runs from 10 am to 12 noon and parking is free for 2 hours.", "The class runs from 10 am to 1 pm and parking is free for 2 hours."],
  ["The shed opens from 10 am to 1 pm, 3 hours before the tide.", "The shed opens from 9 am to 1 pm, 3 hours before the tide."],
  ["The plan for 2025 to 2030 rests on a five-year loan.", "The plan for 2025 to 2035 rests on a five-year loan."],
  ["We hired 40 chairs and 4 boxes of 10 glasses.", "We hired 50 chairs and 4 boxes of 10 glasses."],
  ["The shed is open from 8 am to 5 pm (9 hours).", "The shed is open from 8 am to 10 pm (14 hours)."],
  ["The shed is open 08:00-17:00 (9 hours).", "The shed is open 08:00-22:00 (14 hours)."],
  ["The talk runs from 7.30 to 9 pm (90 minutes).", "The talk runs from 11.30 to 1 pm (90 minutes)."],
  // The version of a program, behind its name.
  ["The loft's list was made with tarring_0.20-38 beams_2.1.", "The loft's list was made with needles_1.4-1 beams_2.1."],
  // Clock times, a fall, a score, two numbers.
  ["The shed is staffed 9 to 11 on weekdays.", "The shed is staffed 9 to 5 on weekdays."],
  ["Call between 9 and 11 on weekdays.", "Call between 9 and 5 on weekdays."],
  ["The fee moves from £20 to £40.", "The fee moves from £60 to £40."],
  ["The club won 2–3 matches in May.", "The club won 4–3 matches in May."],
  ["Rows 8 and 12 beds wide are let.", "Rows 14 and 12 beds wide are let."],
  // Not the same thing twice: a reach beside a load, two calls, a share of something else.
  ["The crane lifts 2 tonnes (8 m reach).", "The crane lifts 3 tonnes (8 m reach)."],
  ["We meet at 15:00 CET and again at 17:00 CET.", "We meet at 16:00 CET and again at 17:00 CET."],
  ["Eight of the 20 members came, and 35% of them rowed.", "Nine of the 20 members came, and 35% of them rowed."],
  ["Pay £25 a month, and £40 a year for the locker.", "Pay £30 a month, and £40 a year for the locker."],
])("says nothing where both went, or where they were not the same: %s", async (was, now) => {
  expect(await said(was, now)).toEqual([]);
});
