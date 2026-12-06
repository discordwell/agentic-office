// An existing table's column widths set by doc.format's table action: the grid and each cell take the widths, a
// fixed table width follows them, a null keeps a column, and rejecting gives the old widths back.
import type { DocState } from "@agentic-office/contracts";
import type { DocOp } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { verifyEffect } from "../guard/index.ts";
import { revisionsOf } from "../revisions/registry/index.ts";
import { rejectRevisions } from "../revisions/write/index.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { apply, mainXml, open } from "./ops.fixture.ts";
import { failures, rowsOf, span, tc, tr, write } from "./tables.fixture.ts";

const dxa = (w: number): string => `<w:tcW w:w="${w}" w:type="dxa"/>`;
/** A form's table, 3000 and 2000 twips wide, its width fixed at their sum, a heading row across both columns. */
const form = (): DocState =>
  open({
    body: [
      p(r("Before.")),
      `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="2000"/></w:tblGrid>${[
        tr([tc("School history", `${dxa(5000)}${span(2)}`)]),
        tr([tc("School or department name", dxa(3000)), tc("Start date", dxa(2000))]),
      ].join("")}</w:tbl>`,
      p(r("After.")),
    ].join(""),
  });

const tableOf = (s: DocState) => {
  const t = rowsOf(s)[0];
  if (t === undefined) throw new Error("no row");
  return t.table;
};
const widths = (s: DocState, ws: readonly (number | null)[]): DocOp => ({
  op: "set_table",
  anchor: tableOf(s),
  widths: ws,
});
/** The markup a reader shows: each pending property change's record of the old properties left out. */
const shown = (xml: string): string =>
  xml.replace(/<w:(tblGrid|tblPr|tcPr)Change\b[\s\S]*?<\/w:\1Change>/gu, "");
const grid = (xml: string): string[] =>
  [...shown(xml).matchAll(/<w:gridCol w:w="(\d+)"\/>/gu)].map((m) => m[1] ?? "");
const cells = (xml: string): string[] =>
  [...shown(xml).matchAll(/<w:tcW w:w="(\d+)" w:type="(\w+)"\/>/gu)].map((m) => `${m[1]} ${m[2]}`);
const tableWidth = (xml: string): string | undefined =>
  /<w:tblW w:w="(\d+)" w:type="dxa"\/>/u.exec(shown(xml))?.[1];

describe("a table's column widths", () => {
  test.each(["tracked", "direct"] as const)(
    "go into its grid, each cell's width and its fixed width, %s",
    (mode) => {
      const base = form();
      const out = write(base, [widths(base, [216, 72])], mode);
      expect(verifyEffect(base, out.next, out.effect)).toEqual([]);
      expect(failures(base, out, mode)).toEqual([]);
      const now = mainXml(out.next);
      // 216 pt and 72 pt are 4320 and 1440 twentieths of a point.
      expect([grid(now), tableWidth(now)]).toEqual([["4320", "1440"], "5760"]);
      expect(cells(now)).toEqual(["5760 dxa", "4320 dxa", "1440 dxa"]);
    },
  );

  test("tracked, are given back by rejecting the change", () => {
    const base = form();
    const out = write(base, [widths(base, [216, 72])], "tracked");
    const keys = revisionsOf(out.next.doc).entries.map((e) => e.key);
    expect(keys.length).toBeGreaterThan(0);
    const xml = mainXml(rejectRevisions(out.next, keys));
    expect([grid(xml), tableWidth(xml), cells(xml)]).toEqual([
      ["3000", "2000"],
      "5000",
      ["5000 dxa", "3000 dxa", "2000 dxa"],
    ]);
  });

  test("keep a column given as null", () => {
    const base = form();
    const xml = mainXml(write(base, [widths(base, [null, 150])], "direct").next);
    expect(grid(xml)).toEqual(["3000", "3000"]);
    expect(cells(xml)).toEqual(["6000 dxa", "3000 dxa", "3000 dxa"]);
  });

  test("are refused when they do not name every column", () => {
    const base = form();
    const out = apply(base, [widths(base, [200])], "direct");
    expect(out.ok ? null : out.reason).toMatchObject({
      code: "invalid_input",
      issues: [{ problem: "1 widths for 2 columns" }],
    });
  });
});
