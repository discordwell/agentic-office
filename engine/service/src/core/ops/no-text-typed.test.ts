// An edit of words at a table's, a row's or a cell's anchor, refused for a typed tool's call (ApplyContext.words
// "tools", as session/docx/core.ts sends it): the refusal names only the tools and fields that call can send, never an
// op or a field only the core takes (a table's widths, a cell's fill), and the doc.format item it names applies as
// that tool's input becomes an op.
import type { DocState, FormatItem } from "@agentic-office/contracts";
import type { AnchorId, DocOp, DraftRev } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { formatIssue, formatOp } from "../../session/docx/format-input.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { applyOps } from "./apply.ts";
import { apply, context, open } from "./ops.fixture.ts";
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

/** What the refusal of an edit of words at `anchor` expects, for a typed tool's call. */
function expectedAt(s: DocState, anchor: AnchorId): string {
  const op: DocOp = { op: "replace_text", anchor, expect: "Desk", replace: "Chair" };
  const ctx = { ...context("tracked"), words: "tools" as const };
  const out = applyOps(s, { base: 0 as DraftRev, ops: [op] }, ctx);
  if (out.ok || out.reason.code !== "invalid_input") throw new Error(JSON.stringify(out));
  return out.reason.issues.find((i) => i.path === "anchor")?.expected ?? "";
}

const CORE_ONLY = /set_table|delete_blocks|insert_blocks|widths|fill/u;

describe("the anchor refusal for a typed tool's call", () => {
  test("at a table names doc.format's table action and doc.delete there, and the format applies", () => {
    const s = base();
    const said = expectedAt(s, tableOf(s));
    expect(said).toContain(`doc.format's "table" action at {${tableOf(s)}}`);
    expect(said).toContain(`doc.delete at {${tableOf(s)}}`);
    expect(said).not.toMatch(CORE_ONLY);
    const item: FormatItem = { action: "table", anchor: tableOf(s), borders: "single" };
    expect(formatIssue(item, 0)).toBeNull();
    expect(apply(s, [formatOp((a) => a as AnchorId, item)]).ok).toBe(true);
  });

  test("at a row names doc.delete there and doc.insert after it", () => {
    const s = base();
    const said = expectedAt(s, rowOf(s));
    expect(said).toContain(`doc.delete at {${rowOf(s)}}`);
    expect(said).toContain("doc.insert after it with cells");
    expect(said).not.toMatch(CORE_ONLY);
  });

  test("at a cell names a paragraph in it and no way a typed call lacks", () => {
    const s = base();
    const said = expectedAt(s, cellOf(s));
    expect(said).toBe("the anchor of a paragraph in it for its words");
  });
});
