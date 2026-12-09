// An edit of words at a table's, a row's or a cell's anchor, which hold no text of their own: the refusal names a
// paragraph in it for its words and the ops that change it as a whole, each at its anchor, and the op it names at
// that anchor applies.
import type { DocState } from "@agentic-office/contracts";
import type { AnchorId, DocOp } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { p, r } from "../wml/docx.fixture.ts";
import { apply, open, texts } from "./ops.fixture.ts";
import { blocksOf, rowsOf, tbl, tc, tr } from "./tables.fixture.ts";

const base = (): DocState =>
  open({
    body: [
      p(r("Costs below.")),
      tbl([tr([tc("Item"), tc("Cost")]), tr([tc("Desk"), tc("40")])], [3000, 2000]),
      p(r("After.")),
    ].join(""),
  });

const tableOf = (s: DocState): AnchorId =>
  blocksOf(s).find((b) => b.kind === "table")?.anchor ?? ("" as AnchorId);
const rowOf = (s: DocState): AnchorId => rowsOf(s)[1]?.anchor ?? ("" as AnchorId);
const cellOf = (s: DocState): AnchorId => rowsOf(s)[1]?.grid[0]?.anchor ?? ("" as AnchorId);

/** The refusal's one issue at path "anchor", when an edit of words at `anchor` is refused with it. */
function refusedAt(s: DocState, op: DocOp): { expected: string; didYouMean: string | null } {
  const out = apply(s, [op]);
  if (out.ok || out.reason.code !== "invalid_input") throw new Error(JSON.stringify(out));
  const issue = out.reason.issues.find((i) => i.path === "anchor");
  if (issue === undefined) throw new Error(JSON.stringify(out.reason));
  return { expected: issue.expected, didYouMean: issue.didYouMean };
}

const named = (expected: string, op: string): string | null =>
  new RegExp(`${op} at \\{([0-9a-z]{6})\\}`, "u").exec(expected)?.[1] ?? null;

describe("an edit of words at an anchor that holds none", () => {
  test.each([
    ["a table", tableOf],
    ["a row", rowOf],
    ["a cell", cellOf],
  ] as const)("at %s names a paragraph in it", (_, at) => {
    const s = base();
    const said = refusedAt(s, {
      op: "replace_text",
      anchor: at(s),
      expect: "Desk",
      replace: "Chair",
    });
    expect(texts(s).find((b) => b.anchor === said.didYouMean)?.text).toBe(
      at === tableOf ? "Item" : "Desk",
    );
  });

  test("at a table names set_table and delete_blocks at the table, and set_table there applies", () => {
    const s = base();
    const said = refusedAt(s, { op: "set_style", anchor: tableOf(s), style: "Heading 1" });
    expect(named(said.expected, "set_table")).toBe(tableOf(s));
    expect(named(said.expected, "delete_blocks")).toBe(tableOf(s));
    const out = apply(s, [{ op: "set_table", anchor: tableOf(s), borders: "none" }]);
    expect(out.ok).toBe(true);
  });

  test("at a row names delete_blocks at the row and set_table at its table, and the delete applies", () => {
    const s = base();
    const said = refusedAt(s, {
      op: "replace_text",
      anchor: rowOf(s),
      expect: "Desk",
      replace: "Chair",
    });
    expect(named(said.expected, "delete_blocks")).toBe(rowOf(s));
    expect(named(said.expected, "set_table")).toBe(tableOf(s));
    const out = apply(s, [
      { op: "delete_blocks", targets: [{ anchor: rowOf(s), expect: "Desk" }] },
    ]);
    expect(out.ok).toBe(true);
  });

  test("at a cell names set_table at its table with the cell, and that fill applies", () => {
    const s = base();
    const said = refusedAt(s, {
      op: "replace_text",
      anchor: cellOf(s),
      expect: "Desk",
      replace: "Chair",
    });
    expect(named(said.expected, "set_table")).toBe(tableOf(s));
    expect(said.expected).toContain(cellOf(s));
    const out = apply(s, [
      { op: "set_table", anchor: tableOf(s), cells: [{ anchor: cellOf(s), fill: "D9E2F3" }] },
    ]);
    expect(out.ok).toBe(true);
  });
});
