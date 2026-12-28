// What the looks of a chart's series went by, said in a receipt where lines give them other names or places: a chart led
// on by a month keeps each look at its place, and one a series is taken out of or put into keeps each with its name.
import type { SheetChartFact } from "@agentic-office/contracts";

export const LOOKS_SAID: Readonly<Record<NonNullable<SheetChartFact["looks"]>, string>> = {
  place: "new data in the same places, so labels, colours, lines and marks stay with the place",
  name: "the look of each series that stays goes with its name",
};
