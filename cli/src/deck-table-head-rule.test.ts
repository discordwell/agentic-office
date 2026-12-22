// A table typed as Markdown has it, a rule of dashes under its head, `| --- | :-: |`, is made with its rows alone: the
// rule is no row of the table, on a new slide, in a placeholder and on a slide that stands. A row of single dashes,
// which says there is nothing there, stays.
import { afterEach, expect, it } from "vitest";
import { ao, pieceAdded } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck, slideOf } from "./testing/new-deck.ts";

afterEach(removeCopies);

/** The words of each row of slide n's one table. */
function rowsOf(file: string, n: number): string[] {
  const all = slideOf(file, n).slide.pieces.flatMap((p) => (p.table == null ? [] : [p.table]));
  expect(all).toHaveLength(1);
  return (all[0]?.rows ?? []).map((r) =>
    r.cells.map((c) => (c.text?.paragraphs ?? []).map((x) => x.runs.map((q) => ("text" in q ? q.text : "")).join("")).join("/")).join(" | "),
  );
}

const ROWS = ["Quay | Depth", "North | 2.1 m", "South | 3.4 m"];
const typed = (rule: string, first = "table"): string =>
  `${first}\n${["| Quay | Depth |", rule, "| North | 2.1 m |", "| South | 3.4 m |"].map((l) => `  ${l}`).join("\n")}`;

it.each([
  ["a new slide", '# slide · layout "Title Only"\ntitle: Quays\n', "| --- | --- |", "table"],
  ["a placeholder", '# slide · layout "Title and Content"\ntitle: Quays\n', "|:------|------:|", "content: table"],
])("makes a table typed with a rule under its head on %s of its rows alone", async (_, head, rule, first) => {
  const { file, saved } = await newDeck(`${head}${typed(rule, first)}`);
  expect(saved).not.toMatch(/ot written/u);
  expect(rowsOf(file, 2)).toEqual(ROWS);
});

it("makes it so on a slide that stands, and has nothing to save after", async () => {
  const { file } = await newDeck('# slide · layout "Title Only"\ntitle: Quays');
  pieceAdded(file, 2, typed("| :-: | --- |"));
  expect((await ao("save", file)).exit).toBe(0);
  expect(rowsOf(file, 2)).toEqual(ROWS);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});

it("keeps a row of single dashes", async () => {
  const { file } = await newDeck(`# slide · layout "Title Only"\ntitle: Quays\n${typed("| - | - |")}`);
  expect(rowsOf(file, 2)).toEqual([ROWS[0], "- | -", ...ROWS.slice(1)]);
});
