// The two view switches and the read forms: wb-noclass prints no class, no ⚑ and no departures, and names each
// column's number format; X-B prints cells, never regions; a later window of a region prints one line in place of its
// profiles; a read of one sheet starts READ; a cut result says so; and find prints a hit's row as a table in X-A and
// cell by cell in X-B.
import { callRenderer } from "@agentic-office/tools";
import type { DraftRev } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { GOLDEN_SHEET_PROJECTION } from "../../fixtures/sheet/golden-sheet.ts";
import type { FindOutput } from "../sheet/find.ts";
import type { SheetProjection, SheetView } from "../sheet/projection.ts";
import { SHEET_TOOLS } from "../tools/sheet-tools.ts";
import { renderFind, renderSheetProjection } from "./index.ts";

const mcp = callRenderer("mcp", SHEET_TOOLS);
const P = GOLDEN_SHEET_PROJECTION;
const XA = { view: "x_a", classes: true } as const;
const lines = P.sheets[0] as Extract<SheetView, { view: "regions" }>;

describe("arm wb-noclass", () => {
  const text = renderSheetProjection(P, { view: "x_a", classes: false }, 16_000, mcp);
  test("prints no classes line, no class name, no ⚑ and no departures", () => {
    expect(text).not.toMatch(/^styles:/mu);
    expect(text).not.toMatch(/\bS\d\b/u);
    expect(text).not.toContain("⚑");
    expect(text).not.toContain("departs:");
  });
  test("names each column's number format where X-A names its class", () => {
    expect(text).toContain('C "FY26 actual"   input · number · $#,##0 · 207 filled');
  });
});

describe("X-B", () => {
  const text = renderSheetProjection(P, { view: "x_b", classes: true }, 16_000, mcp);
  test("prints each cell as address, stored value and format, and no region, profile or class", () => {
    expect(text).toContain("C5 412300 [$#,##0]");
    expect(text).not.toMatch(/^\s*region /mu);
    expect(text).not.toMatch(/^styles:/mu);
  });
});

describe("X-A's irregular fallback", () => {
  test("prints a sheet of cells as X-B does, with layout: irregular", () => {
    const cells: SheetView = {
      view: "cells",
      sheet: "Lines",
      used: "A1:H212",
      frozen: null,
      narrow: [],
      charts: [],
      notes: [],
      filled: 3,
      cells: lines.cells.slice(0, 3),
      more: true,
    };
    const text = renderSheetProjection(
      { ...P, sheets: [cells, P.sheets[1] as SheetView] },
      XA,
      16_000,
      mcp,
    );
    expect(text).toContain('sheet "Lines" · A1:H212 · layout: irregular · 3 cells with content');
    expect(text).toContain('A1 "FY27 stormwater budget, line items" [merged A1:F1]');
  });
});

describe("a later window of a region", () => {
  const later: SheetProjection = {
    ...P,
    sheets: [
      {
        ...lines,
        above: [],
        outside: [],
        window: lines.window === null ? null : { ...lines.window, first: 84, last: 84, rows: [] },
      },
    ],
    footer: {
      sheets: [
        { sheet: "Lines", complete: false, first: 84, last: 90, of: { first: 1, last: 212 } },
      ],
      next: { sheet: "Lines", rows: "91-150" },
    },
  };
  const text = renderSheetProjection(later, XA, 16_000, mcp);
  test("prints one line for the region, with its formulas, its classes and the call for its profiles", () => {
    expect(text).toContain(
      'region A4:F212 · E =D5-C5 · F =IF(C5=0,"",E5/C5) · classes A S2, B S2, C S3, D S3, E S4, F S5 · profiles: sheet_read {"sheet":"Lines"}',
    );
    expect(text).not.toContain("total row 212");
  });
  test("a read of one sheet of two starts READ and ends with its rows and the next call", () => {
    const lines = text.split("\n");
    expect(lines[0]).toBe(
      'READ "FY27 stormwater budget.xlsx" · sheet "Lines" · draft 0 · rows 84 to 90 of 1 to 212',
    );
    expect(lines.at(-1)).toBe(
      'END read · rows 84 to 90 of 1 to 212 · more: yes · next: sheet_read {"sheet":"Lines","rows":"91-150"} · draft 0',
    );
  });
});

describe("a result over its budget", () => {
  test("is cut before the END line, which says it is not complete", () => {
    const text = renderSheetProjection(P, XA, 1_200, mcp);
    expect(text.length).toBeLessThanOrEqual(1_200);
    expect(text.split("\n").at(-1)).toMatch(/^END read · .*not complete/u);
  });
});

describe("find", () => {
  const row = lines.window?.rows[1];
  const out: FindOutput = {
    doc: "FY27 stormwater budget.xlsx",
    draft: 0 as DraftRev,
    query: { text: "Hydrant flushing" },
    sheets: "every sheet",
    hits: [
      {
        at: "Lines!B6",
        sheet: "Lines",
        region: "A4:F212",
        label: "Hydrant flushing",
        header: "Line",
        row:
          row === undefined
            ? { row: 6, cells: [], hidden: false }
            : {
                ...row,
                cells: row.cells.map((c) => (c.col === "B" ? { ...c, shown: `«${c.shown}»` } : c)),
              },
        cells: lines.cells.filter((c) => /^[A-F]6$/u.test(c.at)),
      },
    ],
    groups: [],
    columnFormulas: [{ region: "Lines!A4:F212", line: 'A "Fund" · B "Line" · E "Change" =D5-C5' }],
    kept: [],
    total: 1,
    limit: 50,
    notSearched: ["the charts' titles and labels"],
  };
  test("X-A prints the hit's region, its row as a table and its region's columns", () => {
    const text = renderFind(out, XA, 16_000, mcp);
    expect(text).toContain(
      'Lines!B6 · region A4:F212 · row 6 "Hydrant flushing" · column B "Line"',
    );
    expect(text).toContain("«Hydrant flushing»");
    expect(text).toContain('  columns: A "Fund" · B "Line" · E "Change" =D5-C5');
    expect(text.split("\n").at(-1)).toBe("END find · complete · 1 of 1 · draft 0");
  });
  test("X-B prints the row cell by cell, the hit's value marked, with no region and no columns", () => {
    const text = renderFind(out, { view: "x_b", classes: true }, 16_000, mcp);
    expect(text).toContain('A6 "Water" | B6 "«Hydrant flushing»" | C6 88000 [$#,##0]');
    expect(text).not.toContain("region A4:F212");
    expect(text).not.toContain("columns:");
  });
});
