// The guard over every change: an edit whose words stand somewhere else than it put them, or nowhere, is refused.
import { expect, test } from "vitest";
import { broughtBy, chartLines, linesBy, losesCells, unsaid } from "./stands.ts";

const line = (words: string) => ({ of: "", words });
const lost = (edits: readonly object[], changes: readonly { readonly now: string; readonly edits: readonly number[] }[]) => {
  const told = linesBy(changes, (c) => c.edits, (c) => [c.now]);
  return unsaid(edits.map((e, edit) => ({ edit, said: broughtBy(e, line), there: told(edit) }))).map((r) => [r.edit, r.code, r.words]);
};

test("words that no line of the edit has are named with the edit, though another edit's line has them", () => {
  const edits = [{ line: "a", text: "The fee is due in May" }, { line: "b", text: "Boats of Lowe" }];
  expect(lost(edits, [{ now: "The fee is due in **May**", edits: [0] }, { now: "• Boats of Lowe", edits: [] }])).toEqual([]);
  expect(lost(edits, [{ now: "The fee is due in **May**, says Lowe", edits: [0] }, { now: "• Boats", edits: [1] }])).toEqual([[1, "words_lost", ["of", "lowe"]]]);
});

test("a series' name that went into the alt text of its chart stands in no series", () => {
  const edit = { chart: "c", title: "Boats of Lowe", categories: ["March"], series: [{ name: "Lowe", values: [3] }] };
  const now = (name: string) => [chartLines([{ title: "Boats of Lowe", categories: ["March"], series: [{ name }] }])];
  const refused = (name: string) => unsaid([{ edit: 0, said: broughtBy(edit, line), there: now(name) }]).map((r) => r.words);
  expect([refused("Lowe"), refused("Weston")]).toEqual([[], [["lowe"]]]);
});

test("cells of a row or a column that the same call takes out are no loss", () => {
  const column = { columnAfter: "c", values: ["Crew", "2"] };
  expect([losesCells(column, [[0, column], [1, { remove: "r" }]]), losesCells(column, [[0, column]])]).toEqual([true, false]);
});
