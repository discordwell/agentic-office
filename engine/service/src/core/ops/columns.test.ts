// Columns and new tables as tracked revisions: a column's cells inserted or deleted in every row, a spanning cell
// widened or narrowed instead, the grid changed with them; a new table whose every row is inserted. Each in both
// modes: rejecting gives the base back, and the guard and the hard checks are silent.
import type { DocState } from "@agentic-office/contracts";
import { describe, expect, test } from "vitest";
import { verifyEffect } from "../guard/index.ts";
import { acceptRevisions, rejectRevisions } from "../revisions/write/index.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { anchorOf, mainXml, open } from "./ops.fixture.ts";
import {
  blocksOf,
  failures,
  grid,
  HEADER,
  rowsOf,
  span,
  tbl,
  tc,
  tr,
  write,
} from "./tables.fixture.ts";

const fees = (): DocState =>
  open({
    body: [
      p(r("Before.")),
      p(r("Middle.")),
      tbl(
        [
          tr([tc("Fee schedule", span(2))], HEADER),
          tr([tc("Home"), tc("$6.50")]),
          tr([tc("Shop"), tc("$9.00")]),
        ],
        [3000, 2000],
      ),
      p(r("After.")),
      p(r("End.")),
    ].join(""),
  });

const cellOf = (s: DocState, row: number, k: number): string =>
  rowsOf(s)[row]?.grid[k]?.anchor ?? "";
const gridCols = (s: DocState): string[] =>
  [...mainXml(s).matchAll(/<w:tblGrid>(.*?)<\/w:tblGrid>/gu)].map((m) => m[1] ?? "");

describe.each(["tracked", "direct"] as const)("columns, %s", (mode) => {
  test("a column after the first: a cell in each row, the spanning header widened, the grid one wider", () => {
    const base = fees();
    const out = write(
      base,
      [
        {
          op: "insert_blocks",
          where: "after",
          anchor: cellOf(base, 1, 0) as never,
          blocks: [{ cells: ["", "Rural", "Urban"] }],
        },
      ],
      mode,
    );
    expect(grid(out.next)).toEqual([
      ["Fee schedule"],
      ["Home", "Rural", "$6.50"],
      ["Shop", "Urban", "$9.00"],
    ]);
    expect(rowsOf(out.next)[0]?.grid[0]?.span).toBe(3);
    expect(rowsOf(out.next).map((x) => x.grid.map((c) => c.column))).toEqual([
      [1],
      [1, 2, 3],
      [1, 2, 3],
    ]);
    expect(verifyEffect(base, out.next, out.effect)).toEqual([]);
    expect(failures(base, out, mode)).toEqual([]);
    const back = mode === "tracked" ? rejectRevisions(out.next, out.effect.revisions) : base;
    expect(grid(back)).toEqual(grid(base));
    expect(gridCols(back)).toEqual(gridCols(base));
    const now = gridCols(out.next)[0]?.split("<w:tblGridChange")[0] ?? "";
    expect(now.match(/<w:gridCol /gu)?.length).toBe(3);
  });

  test("a column before the first holds one text per row, and a header row's text where it spans none", () => {
    const base = fees();
    const out = write(
      base,
      [
        {
          op: "insert_blocks",
          where: "before",
          anchor: cellOf(base, 2, 0) as never,
          blocks: [{ cells: ["No.", "1", "2"] }],
        },
      ],
      mode,
    );
    expect(grid(out.next)).toEqual([
      ["No.", "Fee schedule"],
      ["1", "Home", "$6.50"],
      ["2", "Shop", "$9.00"],
    ]);
    expect(verifyEffect(base, out.next, out.effect)).toEqual([]);
    expect(failures(base, out, mode)).toEqual([]);
  });

  test("a cell's anchor deletes its column, narrowing the spanning header", () => {
    const base = fees();
    const out = write(
      base,
      [
        {
          op: "delete_blocks",
          targets: [{ anchor: cellOf(base, 1, 1) as never, expect: "$6.50 | $9.00" }],
        },
      ],
      mode,
    );
    expect(verifyEffect(base, out.next, out.effect)).toEqual([]);
    expect(failures(base, out, mode)).toEqual([]);
    // A tracked draft still shows the deleted cells, empty, each with its pending deletion.
    const tracked = mode === "tracked";
    expect(grid(out.next)).toEqual(
      tracked
        ? [["Fee schedule"], ["Home", ""], ["Shop", ""]]
        : [["Fee schedule"], ["Home"], ["Shop"]],
    );
    expect(rowsOf(out.next)[0]?.grid[0]?.span).toBe(1);
    expect(rowsOf(out.next)[1]?.grid[1]?.pending?.kind).toBe(tracked ? "cell_deletion" : undefined);
    const back = tracked ? rejectRevisions(out.next, out.effect.revisions) : base;
    expect(grid(back)).toEqual(grid(base));
  });
});

describe.each(["tracked", "direct"] as const)("a new table, %s", (mode) => {
  test("plain: a header first row and equal widths, every row inserted", () => {
    const base = fees();
    const out = write(
      base,
      [
        {
          op: "insert_blocks",
          where: "after",
          anchor: anchorOf(base, "Before"),
          blocks: [
            {
              rows: [
                ["Zone", "Rate"],
                ["A", "1%"],
              ],
            },
          ],
        },
      ],
      mode,
    );
    const tables = blocksOf(out.next).filter((b) => b.kind === "table");
    expect(tables.length).toBe(2);
    expect(grid(out.next).slice(0, 2)).toEqual([
      ["Zone", "Rate"],
      ["A", "1%"],
    ]);
    expect(rowsOf(out.next)[0]?.header).toBe(true);
    expect(verifyEffect(base, out.next, out.effect)).toEqual([]);
    expect(failures(base, out, mode)).toEqual([]);
    const back = mode === "tracked" ? rejectRevisions(out.next, out.effect.revisions) : base;
    expect(grid(back)).toEqual(grid(base));
  });

  test("like a table: its widths and its header row", () => {
    const base = fees();
    const like = blocksOf(base).find((b) => b.kind === "table")?.anchor;
    const out = write(
      base,
      [
        {
          op: "insert_blocks",
          where: "before",
          anchor: anchorOf(base, "End"),
          blocks: [{ rows: [["x", "y"]], ...(like === undefined ? {} : { like }) }],
        },
      ],
      mode,
    );
    expect(gridCols(out.next)[1]).toBe(gridCols(base)[0]);
    expect(failures(base, out, mode)).toEqual([]);
  });
});

describe("deciding a column's deletion", () => {
  test("accepting it keeps the anchor of every block after the cells it removes", () => {
    const base = fees();
    const out = write(base, [
      {
        op: "delete_blocks",
        targets: [{ anchor: cellOf(base, 1, 1) as never, expect: "$6.50 | $9.00" }],
      },
    ]);
    const accepted = acceptRevisions(out.next, out.effect.revisions);
    expect(anchorOf(accepted, "After")).toBe(anchorOf(base, "After"));
    expect(anchorOf(accepted, "End")).toBe(anchorOf(base, "End"));
  });
});

describe("a column holding an empty paragraph", () => {
  test.each(["tracked", "direct"] as const)("is deleted whole, %s", (mode) => {
    const base = open({
      body: [
        tbl([tr([tc("Area"), tc("Fee")]), tr(["<w:tc><w:p/></w:tc>", tc("$1")])], [2000, 2000]),
        p(r("After.")),
      ].join(""),
    });
    const out = write(
      base,
      [{ op: "delete_blocks", targets: [{ anchor: cellOf(base, 0, 0) as never, expect: "Area" }] }],
      mode,
    );
    expect(verifyEffect(base, out.next, out.effect)).toEqual([]);
    expect(failures(base, out, mode)).toEqual([]);
  });
});
