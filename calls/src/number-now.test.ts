// The number before a clause while tracked changes are open: Word counts a struck clause until its change is accepted.
import { expect, test } from "vitest";
import { read, type WordLine } from "./index.ts";
import { BY, changed, linesOf, named } from "./testing/calls.ts";
import { ITEM, para, run, table, word } from "./testing/word.ts";

const clause = (text: string): string => para(run(text), { props: ITEM });
const RULES = word(["Oars are dried.", "Sails are aired.", "Dues are paid.", "Gates are shut."].map(clause).join("") + table([["Berths", "Skiff"], ["Tern", "Gig"]]) + clause("Lamps are out."));
/** Each clause's number as it will be, and the one that Word shows now where that is another. */
const numbers = (lines: readonly WordLine[]): unknown[] =>
  lines.flatMap((l) => {
    const own = /⟨(\d+\.)⟩/u.exec(l.text)?.[1] ?? null;
    return own === null && l.numberNow === undefined ? [] : [[own, l.numberNow ?? null]];
  });
const struck = async (words: string, file = RULES): Promise<Uint8Array> => (await changed(file, [{ remove: await named(file, words) }], { ...BY, tracked: true })).file;

test("read gives the number Word shows after a clause that is struck, beside the one it will have", async () => {
  expect(numbers(await linesOf(RULES))).toEqual([["1.", null], ["2.", null], ["3.", null], ["4.", null], ["5.", null]]);
  const one = await struck("Sails");
  expect(numbers(await linesOf(one))).toEqual([["1.", null], ["2.", "3."], ["3.", "4."], ["4.", "5."]]);
  const two = await struck("Gates", one);
  expect(numbers(await linesOf(two))).toEqual([["1.", null], ["2.", "3."], ["3.", "5."]]);
});

test("once the change is accepted or rejected, the two are one again", async () => {
  const one = await struck("Sails");
  const ids = (await linesOf(one)).flatMap((l) => l.pending.map((p) => p.id));
  for (const [decision, left] of [["accept", 4], ["reject", 5]] as const) {
    const { file } = await changed(one, ids.map((id) => (decision === "accept" ? { accept: id } : { reject: id })));
    const r = await read(file);
    if (!r.ok || r.format !== "word") throw new Error("unread");
    expect(numbers(r.lines)).toEqual(Array.from({ length: left }, (_, k) => [`${k + 1}.`, null]));
  }
});
