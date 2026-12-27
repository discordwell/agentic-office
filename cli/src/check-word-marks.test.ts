// ao check on a Word file whose list lines have a mark typed beside the one the list draws; and nothing where the
// figure is part of the words, where one line alone may be chance, or where the old file's lists have them so.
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

const list = (style: string, ...lines: readonly string[]): string => wordFile("Buoys.docx", para("How a buoy is laid.") + lines.map((l) => para(l, style)).join(""));
const bullets = (...lines: readonly string[]): string => list("ListBullet", ...lines);
const numbers = (...lines: readonly string[]): string => list("ListNumber", ...lines);

const STEPS = ["1. It goes where the chart says", "2. The chain is laid first", "3. The buoy follows", "4. Its light is tried at dusk"];

it("names numbers typed in a bulleted list, once with its lines counted", async () => {
  const now = bullets(...STEPS);
  const said =
    '- the text: 4 list lines have two marks each, the list\'s own and a typed one: "• 1. It goes where the chart says", "• 2. The chain is laid first", "• 3. The buoy follows" and 1 more. Take one of the two away from each, the typed one or the list\'s.';
  expect(await findings(now)).toEqual([said]);
  expect(await findings(now, wordFile("Buoys.docx", para("How a buoy is laid.") + STEPS.map((s) => para(s)).join("")))).toEqual([said]);
  expect(await findings(now, copied(now, "was.docx"))).toEqual([]);
});

it("names a number typed again before the one the list draws, and a typed bullet", async () => {
  expect(await findings(numbers("1. Scope", "Fees are paid each spring"))).toEqual([
    '- the text: a list line has two marks, the list\'s own and a typed one: "1. 1. Scope". Take the typed one out: the list draws its own.',
  ]);
  expect(await findings(bullets("• Chain", "Buoy", "Light"))).toEqual([
    '- the text: a list line has two marks, the list\'s own and a typed one: "• • Chain". Take one of the two away from it, the typed one or the list\'s.',
  ]);
});

it("says nothing of new lines with the same two marks as some old ones have, among many that have one", async () => {
  const plain = ["Ropes", "Oars", "Paint", "Tar", "Nails", "Needles", "Lamps", "Buckets", "Flags"];
  const asked = ["3.1.1 A list of the crew", "3.1.2 The plan of the berths", "3.1.3 Notes on the tides"];
  const more = ["3.2.1 A list of the boats", "3.2.2 The plan of the sheds"];
  expect(await findings(bullets(...plain, ...asked, ...more), bullets(...plain, ...asked))).toEqual([]);
  expect(await findings(bullets(...plain, ...asked, "1. Tar the slip", "2. Oil the winch"), bullets(...plain, ...asked))).toEqual([expect.stringContaining('2 list lines have two marks each, the list\'s own and a typed one: "• 1. Tar the slip"')]);
});

it("says nothing of a figure that is part of the words", async () => {
  expect(await findings(bullets("2026 budget", "3 rooms", "1.5 mm of play", "1. May is a day off", "2. June is not", "A. Lind lays it", "B. Moe helps"))).toEqual([]);
  expect(await findings(bullets("1. floor, the office", "2. floor, the store", "– 5 degrees at night"))).toEqual([]);
  expect(await findings(numbers("1 chain", "2 buoys", "3 lights"))).toEqual([]);
  expect(await findings(bullets("1. It goes where the chart says", "The chain is laid first"))).toEqual([]);
});
