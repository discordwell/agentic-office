// ao check on the alt text of a plan drawn out of shapes, which names the first and the last month drawn: named once the
// months are others and the words still say the old ones, and not where the words were written anew or say something else.
import { box, writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const COLORS = {
  ...{ dk1: "000000", lt1: "FFFFFF", dk2: "22304A", lt2: "E7E6E6", accent1: "1F4E79", accent2: "C55A11", accent3: "70AD47" },
  ...{ accent4: "FFC000", accent5: "5B9BD5", accent6: "A5A5A5", hlink: "0563C1", folHlink: "954F72" },
};

/** A deck with one plan, a group of these months from the left and a bar under them, and its alt text. */
function plan(months: readonly string[], alt: string): string {
  const label = (text: string, i: number): GPiece => ({ kind: "shape", name: `Month ${i + 1}`, textBox: true, box: box(1 + 1.6 * i, 2, 1.5, 0.4), body: { paras: [{ runs: [{ text, size: 14 }] }] } });
  const bar: GPiece = { kind: "shape", name: "Bar", box: box(1, 3, 1.6 * months.length, 0.4), fill: { rgb: "7A2E3A" } };
  // The last month comes first in the file, as a script adds one: where it stands counts.
  const labels = months.map(label);
  const group: GPiece = { kind: "group", name: "Dredging plan", alt, box: box(1, 2, 1.6 * months.length, 1.4), children: [...labels.slice(-1), ...labels.slice(0, -1), bar] };
  const theme = { name: "Office", colors: COLORS, major: "Calibri", minor: "Calibri" };
  return written("Dredging.pptx", writePptx({ title: "Dredging", theme, sectionTitleSize: 40, slides: [{ layout: "Blank", pieces: [group] }], charts: [], media: [] }));
}
async function alts(now: string, was?: string): Promise<string[]> {
  const { text } = await ao("check", now, ...(was === undefined ? [] : ["--against", was]));
  return text.split("\n").filter((l) => l.includes("alt text"));
}

const SHORT = ["May 2026", "Jun 2026", "Jul 2026", "Aug 2026"];
const ALT = "Dredging from May to August 2026, a bar under the months";

it("names the alt text of a drawn plan that still says the months it began and ended with before", async () => {
  const was = plan(SHORT, ALT);
  expect(await alts(plan([...SHORT, "Sep 2026"], ALT), was)).toEqual([
    `- slide 1, "Dredging plan": its alt text still says "May to August 2026", the first and the last month it drew before; it draws May 2026 to September 2026 now. Say in the alt text what is drawn now: it is all that somebody who hears the slide is told of it.`,
  ]);
  expect(await alts(plan(["Sept", "Oct", "Nov"], ALT), plan(["May", "June", "July", "Aug."], ALT))).toEqual([expect.stringContaining("it draws September to November now")]);
});

it("says nothing where the alt text was written anew, names other months, or the plan ends as it did", async () => {
  const was = plan(SHORT, ALT);
  expect(await alts(plan([...SHORT, "Sep 2026"], "Dredging from May to September 2026"), was)).toEqual([]);
  expect(await alts(plan(["May 2026", "Jul 2026", "Aug 2026"], ALT), was)).toEqual([]);
  expect(await alts(plan([...SHORT, "Sep 2026"], ALT))).toEqual([]);
  const quiet = "No work from June to July 2026";
  expect(await alts(plan([...SHORT, "Sep 2026"], quiet), plan(SHORT, quiet))).toEqual([]);
});
