// A save that undoes the agent's own pending change leaves no mark of it, and a direct save's words inside one stay
// pending: the receipt says each, on its first line and on the change's, where it said "tracked" of the one and "made
// directly" of the other.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;

/** An open file of two lines, tracked, in which the agent has replaced "eight" with "nine". */
async function ferries(): Promise<string> {
  const file = wordFile(
    "Ferry log.docx",
    [para("The ferry leaves at eight."), para("Tickets are sold on board.")].join(""),
  );
  await runAo(["open", file, "--track"], {});
  await edited(file, "eight", "nine", "--track");
  return file;
}
/** The receipt of a save after `from` became `to` in the body. */
async function edited(file: string, from: string, to: string, ...how: string[]): Promise<string> {
  editBody(file, (ls) => ls.map((l) => (l.includes("↳") ? l : l.replace(from, to))));
  const saved = await runAo(["save", file, ...how], {});
  expect(saved.exit, saved.text).toBe(0);
  return saved.text;
}
const marks = (file: string): number => (mainXml(file).match(/<w:(?:ins|del) /gu) ?? []).length;

it("a line typed back to its words before the pending change is said to leave nothing tracked", async () => {
  const file = await ferries();
  const said = await edited(file, "nine", "eight", "--track");
  expect(marks(file)).toBe(0);
  expect(said).toMatch(
    /^Saved Ferry log\.docx: 1 change, which takes back what was pending and tracks nothing new\.$/mu,
  );
  expect(said).toContain('" (takes back a pending change of yours, which leaves no mark of it)');
});

it.each([
  ["as it was leaves nothing tracked", "The **last** ferry waits.", 0],
  ["without its bold is written so", "The last ferry waits.", 4],
] as const)("a line with a bold word rewritten whole and typed back %s", async (_, line, left) => {
  const run = (words: string, rPr = ""): string => `<w:r>${rPr}<w:t xml:space="preserve">${words}</w:t></w:r>`;
  const file = wordFile("Ferry log.docx", `<w:p>${run("The ")}${run("last", "<w:rPr><w:b/></w:rPr>")}${run(" ferry waits.")}</w:p>`);
  await runAo(["open", file, "--track"], {});
  await edited(file, "The **last** ferry waits.", "Nobody came ashore at all.");
  await edited(file, "Nobody came ashore at all.", line);
  expect(marks(file)).toBe(left);
  expect(bodyLines(file)[0]).toContain(line);
});

it("beside a change that is tracked, the one that takes back is counted apart", async () => {
  const file = await ferries();
  editBody(file, (ls) => ls.map((l) => l.replace("on board", "ashore")));
  const said = await edited(file, "at nine", "at eight", "--track");
  expect(marks(file)).toBe(2);
  expect(said).toContain('2 changes, tracked as "Agent", but for 1 that takes back what was pending.');
  expect(said).toMatch(/"on board" → "ashore"$/mu);
});

it("the agent's own new line taken out again is said to leave nothing tracked", async () => {
  const file = await ferries();
  const dogs = (l: string): boolean => l.includes("Dogs ride free.");
  editBody(file, (ls) => ls.flatMap((l) => (l.includes("Tickets") ? ["Dogs ride free.", l] : [l])));
  await runAo(["save", file, "--track"], {});
  editBody(file, (ls) => ls.filter((l) => !dogs(l) && !l.includes("paragraph break")));
  const saved = await runAo(["save", file, "--track"], {});
  expect(mainXml(file)).not.toContain("Dogs");
  expect(saved.text).toContain('deleted "Dogs ride free." (takes back a pending change of yours');
  expect(saved.text).toContain("tracks nothing new");
});

it("a direct save inside a pending change says its words stay pending", async () => {
  const file = await ferries();
  await runAo(["close", file], {});
  await runAo(["open", file], {});
  const said = await edited(file, "nine", "ten");
  expect(marks(file)).toBe(2);
  expect(said).toContain(
    "made directly, but for words in pending changes of yours, which stay tracked.",
  );
  expect(said).toContain('"at nine" → "at ten" (touches a pending change of yours, which stays pending)');
});

it("a change that touches no pending one is said as before", async () => {
  const file = await ferries();
  expect(await edited(file, "on board", "ashore", "--track")).toContain(
    '1 change, tracked as "Agent".',
  );
});
