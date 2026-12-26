// Sums a text prints with their results: which do not work out, with what they make in the result's own form, and
// which only look like sums or are right by their rounding, their units or another reading of a figure.
import { describe, expect, it } from "vitest";
import { resultsLost, wrongSumsIn } from "./printed-sums.ts";

const said = (text: string): string[] => wrongSumsIn(text).map((w) => `${w.sum} = ${w.makes}, not ${w.shows}`);

describe("a printed sum that does not work out", () => {
  it.each([
    ["Step 1: P = 0.8 ÷ 1,000 = 0.008 kW", "0.8 ÷ 1,000 = 0.0008, not 0.008"],
    ["Step 1: t = 30 ÷ 60 = 0.3 h", "30 ÷ 60 = 0.5, not 0.3"],
    ["£12 × 3 = £360", "£12 × 3 = £36, not £360"],
    ["Fee: 12 hours × £35.50 = £436.00 a week", "12 hours × £35.50 = £426.00, not £436.00"],
    ["In all 1,250 + 480 = 1,830 bricks", "1,250 + 480 = 1,730, not 1,830"],
    ["Summe: 1.250,00 € + 237,50 € = 1.478,50 €", "1.250,00 € + 237,50 € = 1.487,50 €, not 1.478,50 €"],
    ["(12 + 14) × 3 = 87", "(12 + 14) × 3 = 78, not 87"],
    ["The deposit is 20% of £4,000 = £80", "20% of £4,000 = £800, not £80"],
    ["40% of 120 is 58", "40% of 120 = 48, not 58"],
    ["She got 12/15 = 85% of them right", "12/15 = 80%, not 85%"],
    ["£120 − 10% = £110", "£120 − 10% = £108, not £110"],
    ["£1.2m × 3 = £3.9m", "£1.2m × 3 = £3.6, not £3.9"],
    ["Margin. A 10% margin on the £77,100 total is £7,420.", "10% margin on the £77,100 total = £7,710, not £7,420"],
    ["= 3 x 45 = 145", "3 x 45 = 135, not 145"],
  ])("%s", (text, wrong) => {
    expect(said(text)).toEqual([wrong]);
  });
});

describe("no sum that is wrong", () => {
  it.each([
    ["is right: 0.8 ÷ 1,000 = 0.0008; £12 × 3 = £36; 12/15 = 80%; 20% of £4,000 is £800; (12 × 3 = 36)"],
    ["is right by its rounding: 100 ÷ 3 = 33.3; £33.33 × 3 = £100.00; 1,234 × 3 = 3,700; 2 ÷ 3 = 67%; 2 ÷ 3 = 0.66"],
    ["is right the other way its marks read: 0,8 ÷ 1.000 = 0,0008; 1.250 × 2 = 2,5; 1 250 × 3 = 3 750"],
    ["has a power or a note set flat: 5 × 103 = 5,000; 12 × 3 = 361"],
    ["changes the unit: 500 g × 4 = 2 kg; 90 min × 2 = 3 h; £4,800 × 5% = £20 a month; $1.5 million × 2% = $30,000"],
    ["is a range or a scale of marks: 90-100 = 4; 0 – 4 = 1; 10–12 = 2 points"],
    ["names things by number: Phases 1 + 2 = 12 weeks; Level 3 + 4 = 40 points"],
    ["is a formula or a code: 2a + 3 = 7; y = 2x + 3 = 7; x + 3 × 4 = 20; A4 + 3 = 9; v1.2 + 3 = 5; 1/2 = 13 mm; 1/31/12 = 2; √16 + 2 = 6"],
    ["is a clock's: 9.45 + 0.30 = 10.15; 3 + 4 May = 2 days"],
    ["tells the figure with its share or less it, or another thing: a 10% rise on £400 is £440; a 25% discount on £400 is £300; a 2% fee on £400 is £25 at least"],
    ["goes on: 2 + 3 = 5 × 4 = 20; 17 ÷ 5 = 3 r 2; 2 x 4 = 38 × 89 mm; 1 + 1 = 3"],
  ])("%s", (text) => {
    expect(said(text)).toEqual([]);
  });
});

describe("a sum that lost its result", () => {
  const lost = (was: string, now: string): string[] => resultsLost(was, now).map((l) => `${l.sum}, was ${l.was}`);
  it.each([
    ["Step 4: cost = 0.76 × 24.50p = 18.62p a wash", "Step 4: cost = 1.27 × 26.35p a wash", "1.27 × 26.35p, was 0.76 × 24.50p = 18.62p"],
    ["Peat: 12 loads × £35 = £420", "Peat: 14 loads × £35", "14 loads × £35, was 12 loads × £35 = £420"],
    ["2 × 3 = 6 m, then 6 × £4 = £24", "2 × 5 = 10 m, then 10 × £4", "10 × £4, was 6 × £4 = £24"],
  ])("%s", (was, now, said) => {
    expect(lost(was, now)).toEqual([said]);
  });
  it.each([
    ["Peat: 12 loads × £35 = £420", "Peat: 14 loads × £35 = £490"],
    ["Peat: 12 loads × £35 = £420", "Peat: 14 loads × £35, which comes to £490"],
    ["Peat: 12 loads × £35 = £420", "£490 for peat (14 loads × £35)"],
    ["Cost: 40 × 26p = 1,040p", "Cost: 40 × 28p, so £11.20"],
    ["Cost: 9.5 × 0.08 = 0.76 kWh", "Cost: 9.5 × 0.1333 ≈ 1.27 kWh"],
    ["Peat: 12 loads × £35 = £420", "Peat at £35 a load"],
    ["Boards of 2 × 4, 12 × £3 = £36", "Boards of 2 × 4, for £36"],
  ])("is none in %s, then %s", (was, now) => {
    expect(lost(was, now)).toEqual([]);
  });
});
