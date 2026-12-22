// What a table edit refuses, typed, before it writes anything: another author's pending change in the cells or table
// a new column goes beside, though not in the row a new row does, a cell count that does not fit, text in a cell that continues a merge, what deleting
// a paragraph refuses, Word's repeated grid change on a column edit, an edit of a block that holds no text, two edits
// of one table that cannot both be written, and a table's cells where only a paragraph's text goes (a note's blocks,
// links).
import type { DocState } from "@agentic-office/contracts";
import type { AnchorId, DocOp } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { p, r } from "../wml/docx.fixture.ts";
import { anchorOf, apply, open } from "./ops.fixture.ts";
import { blocksOf, CONTINUE, RESTART, rowsOf, tbl, tc, tr } from "./tables.fixture.ts";

const priya = 'w:author="Talia Ferro" w:date="2026-11-02T10:31:00Z"';
const GRID_CHANGE =
  '<w:tblGridChange w:id="0"><w:tblGrid><w:gridCol w:w="2500"/><w:gridCol w:w="2500"/></w:tblGrid></w:tblGridChange>';

/** Two tables: the first with another author's pending insertion in a row, the second with Word's grid changes. */
function base(): DocState {
  const table = (rows: readonly string[], grid = ""): string =>
    tbl(rows, [3000, 2000]).replace("</w:tblGrid>", `${grid}</w:tblGrid>`);
  return open({
    body: [
      p(r("Intro.")),
      table([
        tr([tc("Area", RESTART), tc("North")]),
        tr([tc("", CONTINUE), tc("South")]),
        tr([
          tc("Pending"),
          `<w:tc><w:p><w:ins w:id="7" ${priya}>${r("added")}</w:ins></w:p></w:tc>`,
        ]),
        tr([
          tc("Noted"),
          `<w:tc><w:p><w:commentRangeStart w:id="5"/>${r("note")}<w:commentRangeEnd w:id="5"/></w:p></w:tc>`,
        ]),
      ]),
      p(r("Between.")),
      table([tr([tc("One"), tc("Two")]), tr([tc("Three"), tc("Four")])], GRID_CHANGE),
      p(r("Between again.")),
      table([tr([tc("Five"), tc("Six")])], GRID_CHANGE),
      p(r("Last.")),
    ].join(""),
  });
}

const row = (s: DocState, k: number): AnchorId => rowsOf(s)[k]?.anchor ?? ("" as AnchorId);
const cell = (s: DocState, k: number, c: number): AnchorId =>
  rowsOf(s)[k]?.grid[c]?.anchor ?? ("" as AnchorId);
const table = (s: DocState, k: number): AnchorId =>
  blocksOf(s).filter((b) => b.kind === "table")[k]?.anchor ?? ("" as AnchorId);

const cases: readonly {
  readonly name: string;
  readonly ops: (s: DocState) => DocOp[];
  readonly code: string;
  readonly shape?: string;
}[] = [
  {
    name: "a row of three texts for two cells",
    ops: (s) => [
      {
        op: "insert_blocks",
        where: "after",
        anchor: row(s, 3),
        blocks: [{ cells: ["a", "b", "c"] }],
      },
    ],
    code: "invalid_input",
  },
  {
    name: "a column of two texts for four rows",
    ops: (s) => [
      { op: "insert_blocks", where: "after", anchor: cell(s, 4, 0), blocks: [{ cells: ["a"] }] },
    ],
    code: "invalid_input",
  },
  {
    name: "text in a new cell that continues a vertical merge",
    ops: (s) => [
      {
        op: "insert_blocks",
        where: "after",
        anchor: row(s, 0),
        blocks: [{ cells: ["x", "West"] }],
      },
    ],
    code: "invalid_input",
  },
  {
    name: "a column inserted in a table with Word's repeated grid change",
    ops: (s) => [
      {
        op: "insert_blocks",
        where: "after",
        anchor: cell(s, 4, 0),
        blocks: [{ cells: ["a", "b"] }],
      },
    ],
    code: "unsafe_revision_shape",
    shape: "duplicate_id",
  },
  {
    name: "a table whose grid holds Word's repeated grid change, deleted whole",
    ops: (s) => [{ op: "delete_blocks", targets: [{ anchor: table(s, 2), expect: "Five" }] }],
    code: "unsafe_revision_shape",
    shape: "duplicate_id",
  },
  {
    name: "an edit of a row, which holds no text of its own",
    ops: (s) => [{ op: "replace_text", anchor: row(s, 4), expect: "One", replace: "Uno" }],
    code: "invalid_input",
  },
  {
    name: "a row's expect that is not its cells' text",
    ops: (s) => [{ op: "delete_blocks", targets: [{ anchor: row(s, 4), expect: "Three" }] }],
    code: "expected_text_mismatch",
  },
  {
    name: "a column inserted and a row inserted in one table in one call",
    ops: (s) => [
      { op: "insert_blocks", where: "after", anchor: row(s, 0), blocks: [{ cells: ["", "West"] }] },
      {
        op: "insert_blocks",
        where: "before",
        anchor: cell(s, 0, 1),
        blocks: [{ cells: ["", "", "", ""] }],
      },
    ],
    code: "batch_overlap",
  },
  {
    name: "a new table of rows of two lengths",
    ops: (s) => [
      {
        op: "insert_blocks",
        where: "before",
        anchor: anchorOf(s, "Intro"),
        blocks: [{ rows: [["a", "b"], ["c"]] }],
      },
    ],
    code: "invalid_input",
  },
  {
    name: "cells at a paragraph anchor",
    ops: (s) => [
      {
        op: "insert_blocks",
        where: "after",
        anchor: anchorOf(s, "Intro"),
        blocks: [{ cells: ["a"] }],
      },
    ],
    code: "invalid_input",
  },
];

describe("table refusals", () => {
  test.each(cases)("$name is refused with $code", ({ ops, code, shape }) => {
    const s = base();
    const out = apply(s, ops(s));
    expect(out.ok ? "applied" : out.reason.code).toBe(code);
    const got =
      !out.ok && out.reason.code === "unsafe_revision_shape" ? out.reason.shape : undefined;
    expect(got).toBe(shape);
  });

  test.each([
    ["a row holding another author's pending insertion", (s: DocState) => row(s, 2), "Pending"],
    [
      "a column holding another author's pending insertion",
      (s: DocState) => cell(s, 0, 1),
      "North",
    ],
    ["a row holding a comment's marks", (s: DocState) => row(s, 3), "Noted"],
  ])("%s is deleted as a tracked change", (_name, anchor, expect_) => {
    const s = base();
    const out = apply(s, [
      { op: "delete_blocks", targets: [{ anchor: anchor(s), expect: expect_ }] },
    ]);
    expect(out.ok ? "applied" : out.reason.code).toBe("applied");
  });

  test("a row inserted beside a row holding another author's pending insertion applies, and that stays theirs", () => {
    const s = base();
    const out = apply(s, [
      { op: "insert_blocks", where: "after", anchor: row(s, 2), blocks: [{ cells: ["a", "b"] }] },
    ]);
    expect(out.ok ? "applied" : out.reason.code).toBe("applied");
    const pending = out.ok ? blocksOf(out.next).flatMap((b) => ("text" in b ? b.pending : [])) : [];
    expect(pending.filter((x) => !x.yours).map((x) => x.text)).toEqual(["added"]);
  });

  test("a row inserted in a table with Word's repeated grid change applies: a row writes no grid change", () => {
    const s = base();
    const out = apply(s, [
      { op: "insert_blocks", where: "after", anchor: row(s, 4), blocks: [{ cells: ["a", "b"] }] },
    ]);
    expect(out.ok).toBe(true);
  });

  test("a block holds exactly one of text, cells and rows, and the refusal names what its anchor takes", () => {
    const s = base();
    const expected = (anchor: AnchorId, blocks: object[]): string => {
      const out = apply(s, [{ op: "insert_blocks", where: "after", anchor, blocks }]);
      if (out.ok || out.reason.code !== "invalid_input")
        return out.ok ? "applied" : out.reason.code;
      return out.reason.issues[0]?.expected ?? "";
    };
    const para = "`text` alone, or one block of `rows` for a new table";
    expect(expected(anchorOf(s, "Intro"), [{}])).toBe(para);
    expect(expected(anchorOf(s, "Intro"), [{ text: "a", cells: ["b"] }])).toBe(para);
    expect(expected(row(s, 4), [{}])).toBe("`cells` alone");
  });

  test("only a paragraph's text goes into a note or carries links: a note of cells and a row with links are refused", () => {
    const s = base();
    const code = (op: DocOp): string => {
      const out = apply(s, [op]);
      return out.ok ? "applied" : out.reason.code;
    };
    const link = { expect: "a", target: { url: "https://ao.example/sources/x" } };
    const note: DocOp = {
      op: "insert_note",
      anchor: anchorOf(s, "Intro"),
      expect: "Intro",
      kind: "fn",
      blocks: [{ cells: ["x"] }],
    };
    expect(code(note)).toBe("invalid_input");
    expect(code({ ...note, blocks: [{ text: "x" }] })).toBe("applied");
    const row4 = row(s, 4);
    const cells = { cells: ["a", "b"] };
    const insert = (blocks: object[]): DocOp => ({
      op: "insert_blocks",
      where: "after",
      anchor: row4,
      blocks,
    });
    expect(code(insert([{ ...cells, links: [link] }]))).toBe("invalid_input");
    expect(code(insert([cells]))).toBe("applied");
  });

  test("table and anchor names resolve: the document's table count is what the refusals assume", () => {
    const s = base();
    expect(table(s, 2)).not.toBe("");
    expect(rowsOf(s).length).toBe(7);
  });
});
