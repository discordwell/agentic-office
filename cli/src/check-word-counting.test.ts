// ao check on a Word file whose numbered list goes on counting under a new heading, as every list in one numbered style
// does; and nothing where each starts at 1, where the old file counted on, or where the file means it: its words call an
// item by its number, its items are questions, its numbered paragraphs are all its text, or Word itself typed them.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const OPEN = ["Unlock the gate.", "Switch on the lights.", "Read the tide table."];
const CLOSE = ["Count the boats.", "Lock the gate."];
const NIGHT = ["Leave one light on.", "Set the alarm."];
const steps = (items: readonly string[]): string => items.map((t) => para(t, "ListNumber")).join("");
const part = (heading: string, items: readonly string[], intro = "Work from the gate to the pier."): string =>
  para(heading, "Heading1") + (intro === "" ? "" : para(intro)) + steps(items);
const file = (body: string): string => wordFile("Marina.docx", body);

it("names the headings under which the list goes on, each with its number", async () => {
  const now = file(part("Opening", OPEN) + part("Closing", CLOSE) + part("At night", NIGHT));
  const said =
    '- the text: a numbered list goes on counting under new headings: "Closing" starts at 4 and "At night" at 6. Start it at 1 under each: a w:num of its own for each, with a w:startOverride of 1.';
  expect(await findings(now)).toEqual([said]);
  expect(await findings(now, file(part("Opening", OPEN)))).toEqual([said]);
  expect(await findings(now, copied(now, "was.docx"))).toEqual([]);
});

it("names steps that stand straight under their headings", async () => {
  expect(await findings(file(part("Opening", OPEN, "") + part("Closing", CLOSE, "")))).toHaveLength(1);
});

it("says it of one heading too, and not of a heading that says it goes on", async () => {
  expect(await findings(file(part("Opening", OPEN) + part("Closing", CLOSE)))).toEqual([
    '- the text: a numbered list goes on counting under a new heading: "Closing" starts at 4. Start it at 1 there: a w:num of its own, with a w:startOverride of 1.',
  ]);
  expect(await findings(file(part("Opening", OPEN) + part("Opening, continued", CLOSE)))).toEqual([]);
});

it("says nothing of a file that numbers through on purpose", async () => {
  const both = part("Opening", OPEN) + part("Closing", CLOSE);
  expect(await findings(file(both + para("If a boat is missing at step 4, ring the harbour.")))).toEqual([]);
  expect(await findings(file(part("Your boat", ["How long is it?", "What is its name?"]) + part("Your stay", ["When do you come?", "When do you leave?"])))).toEqual([]);
  const lease = part("The term", ["The tenancy runs for a year.", "It goes on from month to month after that."], "") + part("Rent", ["The rent is paid on the first.", "Late rent bears interest."], "");
  expect(await findings(file(lease))).toEqual([]);
  const clause = (what: string): string => `The holder of a berth ${what} and does so at the holder's own cost, within the time the board gives in writing, and to the satisfaction of the harbour master or of a person the harbour master names for it.`;
  expect(await findings(file(part("The berth", [clause("keeps the berth clean"), clause("mends the ropes")], "") + part("The boat", [clause("insures the boat")], "")))).toEqual([]);
  expect(await findings(file(both.replaceAll("<w:p>", '<w:p w:rsidR="00A12B34">')))).toEqual([]);
});

it("says nothing where the list starts at 1 again under each heading", async () => {
  expect(await findings(file(part("Opening", OPEN) + para("Closing", "Heading1") + para("Work back to the gate.") + CLOSE.map((t) => para(t, "ListBullet")).join("")))).toEqual([]);
});

it("says nothing where a heading was put into a list whose steps keep their numbers", async () => {
  const [all, more] = [file(part("Opening", [...OPEN, ...CLOSE])), file(part("Opening", OPEN) + part("Outside", CLOSE, ""))];
  expect(await findings(more, all)).toEqual([]);
  expect(await findings(file(part("Opening", OPEN) + part("Outside", NIGHT, "")), all)).toEqual([expect.stringContaining('under a new heading: "Outside" starts at 4.')]);
});
