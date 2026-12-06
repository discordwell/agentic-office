// A new table among other inserts at one place. A new file's first save puts every line after its only paragraph: a
// line after a new table there was written after the table's own empty paragraph while the anchors put it before,
// and the save failed on every line. Lines then a new table after a table were refused whole: a new table took no
// table anchor. The guard and the hard checks are silent, and rejecting gives the base back. Tracked, only the last
// insert after the body's last paragraph keeps that paragraph's mark.
import type { DocState } from "@agentic-office/contracts";
import type { AnchorId, DocOp } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { verifyEffect } from "../guard/index.ts";
import { revisionsOf } from "../revisions/registry/index.ts";
import { rejectRevisions } from "../revisions/write/index.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { anchorOf, open, texts } from "./ops.fixture.ts";
import { blocksOf, failures, grid, tbl, tc, tr, write } from "./tables.fixture.ts";

const line = (a: AnchorId, text: string): DocOp => ({
  op: "insert_blocks",
  where: "after",
  anchor: a,
  blocks: [{ text }],
});
const table = (a: AnchorId, rows: string[][]): DocOp => ({
  op: "insert_blocks",
  where: "after",
  anchor: a,
  blocks: [{ rows }],
});

const words = (s: DocState): string[] => texts(s).map((b) => b.text);
/** The body's blocks in order: a paragraph's text, or "table" for a table. */
const order = (s: DocState): string[] =>
  blocksOf(s).flatMap((b) =>
    b.kind === "table" ? ["table"] : "text" in b && b.inCell === null ? [b.text] : [],
  );

function written(base: DocState, ops: readonly DocOp[], mode: "tracked" | "direct"): DocState {
  const out = write(base, ops, mode);
  expect(verifyEffect(base, out.next, out.effect)).toEqual([]);
  expect(failures(base, out, mode)).toEqual([]);
  const keys = revisionsOf(out.next.doc).entries.map((e) => e.key);
  expect(words(rejectRevisions(out.next, keys))).toEqual(
    mode === "tracked" ? words(base) : words(out.next),
  );
  return out.next;
}

describe("a new table among other inserts at one place", () => {
  test("a heading, a table and a line after the body's last paragraph keep their order", () => {
    const base = open({ body: p(r("Staff guide")) });
    const a = anchorOf(base, "Staff guide");
    const rows = [
      ["When", "Who"],
      ["March", "Office"],
    ];
    const next = written(base, [line(a, "Dates"), table(a, rows), line(a, "Roles")], "direct");
    expect(order(next)).toEqual(["Staff guide", "Dates", "table", "Roles"]);
    expect(grid(next)).toEqual(rows);
  });

  test.each(["tracked", "direct"] as const)(
    "a heading, then a new table, after a table, %s",
    (mode) => {
      const base = open({
        body: `${p(r("Dates"))}${tbl([tr([tc("March"), tc("Lists")])], [2000, 2000])}${p(r("End."))}`,
      });
      const t = base.anchors.entries.find((e) => e.kind === "table")?.anchor;
      if (t === undefined) throw new Error("no table");
      const next = written(
        base,
        [line(t, "Roles"), table(t, [["Office", "Sends lists"]]), line(t, "A point after.")],
        mode,
      );
      expect(order(next)).toEqual(["Dates", "table", "Roles", "table", "A point after.", "End."]);
    },
  );

  test("a new table right after a table has an empty paragraph between", () => {
    const base = open({
      body: `${p(r("Dates"))}${tbl([tr([tc("March"), tc("Lists")])], [2000, 2000])}${p(r("End."))}`,
    });
    const t = base.anchors.entries.find((e) => e.kind === "table")?.anchor;
    if (t === undefined) throw new Error("no table");
    const next = written(base, [table(t, [["Office", "Sends lists"]])], "direct");
    expect(order(next)).toEqual(["Dates", "table", "", "table", "End."]);
  });
});

// Tracked, an insert after the body's last paragraph that kept that paragraph's mark would, with a table between two
// of them, make Reject leave an empty paragraph, and the save's reject check would fail with no word to the agent.
describe("tracked inserts after the body's last paragraph", () => {
  const rows = [["When", "Who"]];
  test.each([
    [
      "a heading, a table and a line",
      (a: AnchorId) => [line(a, "Dates"), table(a, rows), line(a, "Roles")],
      ["Staff guide", "Dates", "table", "Roles"],
    ],
    [
      "a heading and a table",
      (a: AnchorId) => [line(a, "Dates"), table(a, rows)],
      ["Staff guide", "Dates", "table", ""],
    ],
    [
      "two lines sent as two inserts",
      (a: AnchorId) => [line(a, "Dates"), line(a, "Roles")],
      ["Staff guide", "Dates", "Roles"],
    ],
  ] as const)("%s: rejecting them gives the body back", (_, ops, after) => {
    const base = open({ body: p(r("Staff guide")) });
    const next = written(base, ops(anchorOf(base, "Staff guide")), "tracked");
    expect(order(next)).toEqual(after);
  });
});
