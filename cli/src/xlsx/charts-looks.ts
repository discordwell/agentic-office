// What the looks of a changed chart's series went by, in the receipt: with their names, or, where the chart was led on
// to new data, with their places. By the number the chart has in the saved file.
import { LOOKS_SAID } from "../chart-looks-said.ts";
import { savedNumber } from "./charts-over.ts";
import type { Sent } from "./send.ts";

/** The receipt's line for each chart whose series lines gave one that stays another place: what the looks went by. */
export function chartLooks(sent: Sent): string[] {
  const calls = sent.applied.map((a) => a.result.charts);
  return calls.flatMap((facts, k) =>
    facts.flatMap((f) => {
      const n = savedNumber(calls, k, f);
      if (f.looks === undefined || n === null) return [];
      const title = f.title === null ? "" : ` "${f.title}"`;
      return [`${f.sheet} chart ${n}${title}: ${f.looks === "place" ? "its series are " : ""}${LOOKS_SAID[f.looks]}`];
    }),
  );
}
