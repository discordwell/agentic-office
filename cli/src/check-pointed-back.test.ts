// ao check on a sentence that points back to a figure, "most of the £1.5m", once the only place that stated it gives
// another: however short the figure is, it can mean none else.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function said(old: readonly string[], now: readonly string[]): Promise<string[]> {
  const file = (lines: readonly string[]): string => wordFile("Appeal.docx", ["The club keeps two slips and a yard by the river.", ...lines].map((l) => para(l)).join(""));
  const { text } = await runAo(["check", file(now), "--against", file(old)], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("still says") || l.includes("still say"));
}

it.each([
  ["We are raising £1.5m to build two more slips.", "£1.8m", "£1.5m", "Most of the £1.5m goes to the yard, and the rest buys skiffs."],
  ["We are raising £450 for new oars.", "£520", "£450", "Half of the £450 is in hand already."],
  ["The club owns 14 skiffs.", "16", "14", "The 14 skiffs are lifted out and washed by hand."],
])("names it: %s", async (states, now, was, points) => {
  expect(await said([states, points], [states.replace(was, now), points])).toEqual([
    expect.stringContaining(`("${points}"): it still says "${was}", where the text now says "${now}". Make them agree, unless it means another figure.`),
  ]);
});

it("names none that gives a figure of its own, that another place states still, or that tells of what was", async () => {
  const hire = "Hire of the hall costs £450.";
  for (const rest of [["The £450 deposit comes back in June."], ["Insurance costs £450.", "The £450 is due in June."], ["The £450 was paid late last year."], ["A new sail costs £450."]])
    expect(await said([hire, ...rest], [hire.replace("£450", "£480"), ...rest])).toEqual([]);
  // The one that pointed back is the one that changed.
  expect(await said([hire, "Half of the £450 is in hand."], [hire, "Half of the £480 is in hand."])).toEqual([]);
});
