// Rows as tracked revisions: inserted beside a row in its shape, deleted with their text, a header row only inside
// the header, a vertical merge kept whole; each in both modes, rejecting back to the base, the effect guard and the
// hard checks silent, and every block the op did not touch keeping its anchor.
import type { DocState } from "@agentic-office/contracts";
import { describe, expect, test } from "vitest";
import { verifyEffect } from "../guard/index.ts";
import { rejectRevisions } from "../revisions/write/index.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { apply, mainXml, open } from "./ops.fixture.ts";
import {
  blocksOf,
  CONTINUE,
  failures,
  grid,
  HEADER,
  RESTART,
  rowsOf,
  tbl,
  tc,
  tr,
  write,
} from "./tables.fixture.ts";

const fees = (): DocState =>
  open({
    body: [
      p(r("Before.")),
      tbl(
        [
          tr([tc("Class"), tc("Fee")], HEADER),
          tr([tc("Home"), tc("$6.50")]),
          tr([tc("Shop"), tc("$9.00")]),
        ],
        [3000, 2000],
      ),
      p(r("After.")),
    ].join(""),
  });

/** The tracked draft with the turn's revisions rejected; the base itself in direct mode, which leaves none. */
const rejected = (
  out: ReturnType<typeof write>,
  mode: "tracked" | "direct",
  base: DocState,
): DocState => (mode === "tracked" ? rejectRevisions(out.next, out.effect.revisions) : base);

const anchors = (s: DocState): Set<string> => new Set(blocksOf(s).map((b): string => b.anchor));

describe.each(["tracked", "direct"] as const)("rows, %s", (mode) => {
  test.each([
    [
      "after the last row",
      2,
      "after",
      [
        ["Class", "Fee"],
        ["Home", "$6.50"],
        ["Shop", "$9.00"],
        ["Farm", "$3.00"],
      ],
    ],
    [
      "before the first body row",
      1,
      "before",
      [
        ["Class", "Fee"],
        ["Farm", "$3.00"],
        ["Home", "$6.50"],
        ["Shop", "$9.00"],
      ],
    ],
    [
      "after the header row",
      0,
      "after",
      [
        ["Class", "Fee"],
        ["Farm", "$3.00"],
        ["Home", "$6.50"],
        ["Shop", "$9.00"],
      ],
    ],
  ] as const)("a row inserted %s lands there in the row's shape", (_name, at, where, want) => {
    const base = fees();
    const row = rowsOf(base)[at]?.anchor;
    if (row === undefined) throw new Error("no row");
    const out = write(
      base,
      [{ op: "insert_blocks", where, anchor: row, blocks: [{ cells: ["Farm", "$3.00"] }] }],
      mode,
    );
    expect(grid(out.next)).toEqual(want);
    expect(rowsOf(out.next).map((x) => x.header)).toEqual([true, false, false, false]);
    expect(verifyEffect(base, out.next, out.effect)).toEqual([]);
    expect(failures(base, out, mode)).toEqual([]);
    for (const a of anchors(base)) expect(anchors(out.next).has(a)).toBe(true);
    const fresh = rowsOf(out.next).find((x) => !anchors(base).has(x.anchor));
    expect(fresh?.grid.every((c) => !anchors(base).has(c.anchor))).toBe(true);
    expect(grid(rejected(out, mode, base))).toEqual(grid(base));
    expect(mode === "direct" ? out.effect.revisions : []).toEqual([]);
  });

  test("a deleted row leaves the view, and every other block keeps its anchor", () => {
    const base = fees();
    const row = rowsOf(base)[1];
    if (row === undefined) throw new Error("no row");
    const out = write(
      base,
      [{ op: "delete_blocks", targets: [{ anchor: row.anchor, expect: "Home | $6.50" }] }],
      mode,
    );
    expect(grid(out.next)).toEqual([
      ["Class", "Fee"],
      ["Shop", "$9.00"],
    ]);
    expect(verifyEffect(base, out.next, out.effect)).toEqual([]);
    expect(failures(base, out, mode)).toEqual([]);
    const gone = new Set<string>([
      row.anchor,
      ...row.grid.map((c) => c.anchor),
      ...row.cells.flat(),
    ]);
    for (const a of anchors(base)) expect(anchors(out.next).has(a)).toBe(!gone.has(a));
    expect(grid(rejected(out, mode, base))).toEqual(grid(base));
  });

  test("a table anchor deletes every row, and the table with them", () => {
    const base = fees();
    const table = blocksOf(base).find((b) => b.kind === "table")?.anchor ?? "";
    const out = write(
      base,
      [{ op: "delete_blocks", targets: [{ anchor: table as never, expect: "Class" }] }],
      mode,
    );
    expect(blocksOf(out.next).filter((b) => b.kind === "table")).toEqual([]);
    expect(verifyEffect(base, out.next, out.effect)).toEqual([]);
    expect(failures(base, out, mode)).toEqual([]);
    expect(grid(rejected(out, mode, base))).toEqual(grid(base));
  });

  // Word writes w:val="0" on every row of some tables: an on/off property, off.
  test.each([
    [0, "before"],
    [2, "after"],
  ] as const)(
    "a w:tblHeader that says off makes no header row, before or after it (%i, %s)",
    (at, where) => {
      const off = '<w:tblHeader w:val="0"/>';
      const base = open({
        body: tbl(
          [
            tr([tc("Class"), tc("Fee")], off),
            tr([tc("Home"), tc("$6.50")], off),
            tr([tc("Shop"), tc("$9.00")], off),
          ],
          [3000, 2000],
        ),
      });
      expect(rowsOf(base).map((x) => x.header)).toEqual([false, false, false]);
      const row = rowsOf(base)[at]?.anchor;
      if (row === undefined) throw new Error("no row");
      const out = write(
        base,
        [{ op: "insert_blocks", where, anchor: row, blocks: [{ cells: ["Farm", "$3.00"] }] }],
        mode,
      );
      expect(rowsOf(out.next).map((x) => x.header)).toEqual([false, false, false, false]);
      expect(failures(base, out, mode)).toEqual([]);
    },
  );
});

describe("vertical merges", () => {
  const merged = (): DocState =>
    open({
      body: [
        tbl(
          [
            tr([tc("Region", RESTART), tc("North")]),
            tr([tc("", CONTINUE), tc("South")]),
            tr([tc("Other"), tc("East")]),
          ],
          [3000, 2000],
        ),
        p(r("After.")),
      ].join(""),
    });

  test("a row inserted inside a merge continues it and takes no text there", () => {
    const base = merged();
    const first = rowsOf(base)[0]?.anchor ?? "";
    const refused = apply(base, [
      {
        op: "insert_blocks",
        where: "after",
        anchor: first as never,
        blocks: [{ cells: ["x", "West"] }],
      },
    ]);
    expect(refused.ok ? "applied" : refused.reason.code).toBe("invalid_input");
    const out = write(base, [
      {
        op: "insert_blocks",
        where: "after",
        anchor: first as never,
        blocks: [{ cells: ["", "West"] }],
      },
    ]);
    const row = rowsOf(out.next)[1];
    expect(row?.grid[0]?.continues).toBe(rowsOf(out.next)[0]?.grid[0]?.anchor);
    expect(rowsOf(out.next)[2]?.grid[0]?.continues).toBe(row?.grid[0]?.anchor);
    expect(failures(base, out, "tracked")).toEqual([]);
    expect(verifyEffect(base, out.next, out.effect)).toEqual([]);
  });

  test("deleting a merge's first row restarts it in the next row", () => {
    const base = merged();
    const first = rowsOf(base)[0]?.anchor ?? "";
    for (const mode of ["tracked", "direct"] as const) {
      const out = write(
        base,
        [{ op: "delete_blocks", targets: [{ anchor: first as never, expect: "Region" }] }],
        mode,
      );
      const rows = rowsOf(out.next);
      expect(rows[0]?.grid[0]?.continues).toBe(null);
      expect(grid(out.next)).toEqual([
        ["", "South"],
        ["Other", "East"],
      ]);
      expect(verifyEffect(base, out.next, out.effect)).toEqual([]);
      expect(failures(base, out, mode)).toEqual([]);
      expect(grid(rejected(out, mode, base))).toEqual(grid(base));
    }
  });
});

describe("rows as LibreOffice writes them", () => {
  test("a row whose paragraphs hold an empty mark properties element, deleted, rejects back to the base", () => {
    const cell = (t: string): string => `<w:tc><w:p><w:pPr><w:rPr/></w:pPr>${r(t)}</w:p></w:tc>`;
    const base = open({
      body: [tbl([tr([cell("A")]), tr([cell("B")])], [3000]), p(r("After."))].join(""),
    });
    const row = rowsOf(base)[0]?.anchor ?? "";
    const out = write(base, [
      { op: "delete_blocks", targets: [{ anchor: row as never, expect: "A" }] },
    ]);
    expect(failures(base, out, "tracked")).toEqual([]);
  });

  test("a row with an empty w:trPr, deleted, rejects back to the base: the honesty check reads an empty one as none", () => {
    const base = open({
      body: [
        tbl(
          [
            tr([tc("A")]).replace("<w:tr>", "<w:tr><w:trPr/>"),
            tr([tc("B")]).replace("<w:tr>", "<w:tr><w:trPr/>"),
          ],
          [3000],
        ),
        p(r("After.")),
      ].join(""),
    });
    const table = blocksOf(base).find((b) => b.kind === "table")?.anchor ?? "";
    const out = write(base, [
      { op: "delete_blocks", targets: [{ anchor: table as never, expect: "A" }] },
    ]);
    expect(failures(base, out, "tracked")).toEqual([]);
  });
});

describe("range markers in a deleted row", () => {
  // A bookmark that starts in the first row and ends after the table, as real files have.
  const marked = (): DocState =>
    open({
      body: [
        tbl(
          [
            tr([
              `<w:tc><w:p><w:bookmarkStart w:id="2" w:name="Terms"/>${r("Class")}</w:p></w:tc>`,
              tc("Fee"),
            ]),
            tr([tc("Home"), tc("$6.50")]),
          ],
          [3000, 2000],
        ),
        p(r("After."), '<w:bookmarkEnd w:id="2"/>'),
      ].join(""),
    });
  const balanced = (xml: string): number[] => [
    xml.split("<w:bookmarkStart").length - 1,
    xml.split("<w:bookmarkEnd").length - 1,
  ];

  test.each(["row", "column"] as const)(
    "a %s deleted in direct mode keeps the start of a bookmark that ends outside it",
    (what) => {
      const s = marked();
      const row = rowsOf(s)[0];
      const anchor = (what === "row" ? row?.anchor : row?.grid[0]?.anchor) ?? ("" as never);
      const out = apply(
        s,
        [
          {
            op: "delete_blocks",
            targets: [{ anchor, expect: what === "row" ? "Class | Fee" : "Class | Home" }],
          },
        ],
        "direct",
      );
      if (!out.ok) throw new Error(`refused: ${JSON.stringify(out.reason)}`);
      expect(balanced(mainXml(out.next))).toEqual([1, 1]);
      expect(grid(out.next)).toEqual(what === "row" ? [["Home", "$6.50"]] : [["Fee"], ["$6.50"]]);
    },
  );
});
