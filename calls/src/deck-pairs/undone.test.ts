// What `change` did to a deck, by every kind of edit: `compare` tells the same list, `join` takes all of it back, and
// takes back one change of several so that the others stand as if it had never been made.
import { expect, test } from "vitest";
import { change, compare, join, read, type DeckChange, type DeckEdit, type DeckLine } from "../index.ts";
import { harbour } from "../testing/deck.ts";

const BY = { author: "Ann Teal" };
const file = harbour();
const reading = await read(file);
if (!reading.ok || reading.format !== "deck") throw new Error("the made deck does not read");
const { lines, facts } = reading;
const line = (words: string): DeckLine => {
  const l = lines.find((x) => x.text.includes(words));
  if (l === undefined) throw new Error(`no line holds ${words}`);
  return l;
};
const cell = (row: string, at: number): string => line(row).cells?.[at]?.cell ?? "";
const slide = (n: number): string => facts.slides[n - 1]?.line ?? "";
const chart = lines.find((l) => l.chart !== undefined)?.line ?? "";
const series = (boats: readonly number[], guests: readonly number[]): { name: string; values: readonly number[] }[] => [{ name: "Boats", values: boats }, { name: "Guests", values: guests }];

const EDITS: Readonly<Record<string, readonly DeckEdit[]>> = {
  "words, a look, a new line and one taken out": [{ line: line("Fees rise").line, text: "• Fees rise by **4%**" }, { after: line("Fees rise").line, text: "• The slip stays free" }, { remove: line("Winter").line }],
  "words, a place and a new box": [{ line: line("Counted at").line, words: "Counted at the pier" }, { line: line("What changes").line, box: [72, 30, 500, 60] }, { after: slide(3), text: "text box · x 1.00 y 6.60 w 4.00 h 0.40: In May" }],
  "cells and a row": [{ cell: cell("Gig", 1), value: "125" }, { cell: cell("Yawl", 2), value: "190" }, { after: line("Yawl").line, text: "| Skiff | 90 | 95 |" }],
  "a cell and a column": [{ cell: cell("Gig", 1), value: "125" }, { columnAfter: cell("Boat | 2026", 2), values: ["2028", "130", "190"] }],
  "a row taken out": [{ remove: line("Gig").line }],
  "a column taken out": [{ removeColumn: cell("Boat | 2026", 1) }],
  "a chart's title, one figure of each series": [{ chart, title: "Boats and guests", series: series([12, 31, 44], [40, 85, 125]) }],
  "a chart's series and its categories": [{ chart, categories: ["Q1", "Q2", "Q3", "Q4"], series: series([12, 30, 44, 20], [40, 85, 120, 60]) }],
  "slides that move and come": [{ move: slide(1), after: slide(3) }, { like: slide(3), after: slide(2), edits: [{ line: line("Visitors").line, words: "Visitors in May" }] }],
  "a slide taken out": [{ remove: slide(3) }],
  "notes, an alt text and a line moved": [{ line: line("Thank the crew").line, words: "Thank the harbour crew." }, { line: line("alt: Boats").line, text: "alt: Two boats" }, { move: line("Winter").line, after: line("For boats over").line }],
};

async function between(old: Uint8Array, now: Uint8Array): Promise<readonly DeckChange[]> {
  const r = await compare(old, now);
  if (!r.ok || r.format !== "deck") throw new Error(JSON.stringify(r));
  return r.changes;
}
async function without(done: Uint8Array, only?: readonly string[]): Promise<Uint8Array> {
  const r = await join({ base: done, theirs: file, now: done }, { ...BY, ...(only === undefined ? {} : { only }) });
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  return r.file;
}
/** What a change says, but for the numbers of where it stands: lines before it may have come or gone. */
const said = (cs: readonly DeckChange[]): string[] => cs.map((c) => `${c.kind} ${c.kind === "moved" ? "" : (c.what ?? "")} ${c.was} → ${c.now}`).sort();

test("what a call changed is told alike by compare, and is taken back whole, or one change of it with the others as they are", async () => {
  for (const [says, edits] of Object.entries(EDITS)) {
    const done = await change(file, edits, BY);
    if (!done.ok || done.format !== "deck") throw new Error(JSON.stringify(done));
    const all = await between(file, done.file);
    expect(done.changes.map(({ edit: _edit, followed: _followed, ...c }) => c)).toEqual(all);
    expect(all.length, says).toBeGreaterThan(0);
    expect((await between(done.file, file)).map((c) => c.id).sort()).toEqual(all.map((c) => c.id).sort());
    expect([says, await between(file, await without(done.file))]).toEqual([says, []]);
    for (const c of all) expect(said(await between(file, await without(done.file, [c.id])))).toEqual(said(all.filter((x) => x !== c)));
  }
});
