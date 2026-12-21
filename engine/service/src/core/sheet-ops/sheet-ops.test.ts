import { describe, expect, test } from "vitest";
import type { RefusalReason } from "@agentic-office/contracts";
import type { SheetKey, StyleClassId } from "@agentic-office/types";
import { packageParts, partXml } from "../opc/index.ts";
import { verifySheetEffect } from "../sheet-write/index.ts";
import { applySheetOps, type SheetCellOp, type SheetOpsOutcome } from "./index.ts";
import {
  at,
  book,
  context,
  num,
  priced,
  range,
  reopen,
  row,
  scripted,
  sheet,
  sheetData,
  withActiveTab,
  type Book,
} from "./ops.fixture.ts";

type Applied = Extract<SheetOpsOutcome, { ok: true }>;

async function apply(b: Book, ops: SheetCellOp[], ctx = context()): Promise<SheetOpsOutcome> {
  return applySheetOps(b, ops, ctx);
}

function applied(o: SheetOpsOutcome): Applied {
  if (!o.ok) throw new Error(`refused: ${JSON.stringify(o.reason)}`);
  return o;
}

const code = (o: SheetOpsOutcome): string | null => (o.ok ? null : o.reason.code);
const reason = <C extends RefusalReason["code"]>(
  o: SheetOpsOutcome,
  c: C,
): Extract<RefusalReason, { code: C }> => {
  if (o.ok || o.reason.code !== c)
    throw new Error(`expected ${c}, got ${o.ok ? "applied" : o.reason.code}`);
  return o.reason as Extract<RefusalReason, { code: C }>;
};

const set = (r: number, c: number, value: unknown, extra: object = {}): SheetCellOp =>
  ({ op: "set_cells", items: [{ at: range(r, c), value, ...extra }] }) as SheetCellOp;

describe("set_cells", () => {
  test("a number written over the one the agent read lands, and its dependents take the engine's values", async () => {
    const b = priced();
    const engine = scripted({ "1!D3": num(150), "1!D7": num(960) });
    const o = applied(await apply(b, [set(3, 2, 5, { expect: 3 })], context({}, engine)));
    const back = reopen(o.next.doc);
    const cell = (r: number, c: number) => back.model.sheets[0]?.cells.get(r, c);
    expect([cell(3, 2)?.input, cell(3, 4)?.cached, cell(7, 4)?.cached]).toEqual([
      { kind: "number", n: 5 },
      { kind: "number", n: 150 },
      { kind: "number", n: 960 },
    ]);
    expect(verifySheetEffect(b, back, o.effect, o.engine)).toEqual([]);
  });

  test("an expect that is not the cell's content is refused, naming the cell of the column that holds it", async () => {
    const r = reason(
      await apply(priced(), [set(3, 2, 7, { expect: 4 })]),
      "expected_value_mismatch",
    );
    expect([r.at, r.label, r.header, r.holders]).toEqual([
      "Items!B3",
      "x3",
      "Qty",
      [{ at: "B4", label: "x4" }],
    ]);
  });

  test("a typed value in a formula column is refused with both calls, and lands with departure: true", async () => {
    const r = reason(await apply(priced(), [set(4, 4, 1, { expect: 160 })]), "formula_column");
    expect(r.options.map((o) => o.tool)).toEqual(["sheet.fill", "sheet.set"]);
    const o = applied(await apply(priced(), [set(4, 4, 1, { expect: 160, departure: true })]));
    expect(o.departures.added.some((d) => d.startsWith("Items!D4"))).toBe(true);
  });

  test("a value keeps its cell's xf, xf 0 too, and an empty data cell with xf 0 takes its column's class", async () => {
    // B3 gets an xf of its own in a column of xf 0; C3 and C6 get xf 0 in a column of $#,##0, and C6 is emptied.
    const plain = applied(
      await apply(priced(), [
        {
          op: "format",
          targets: [
            { range: range(3, 2), props: { numberFormat: "0.00" } },
            { range: range(3, 3), like: at(2, 1) },
            { range: range(6, 3), like: at(2, 1) },
          ],
        },
      ]),
    );
    const styled = applied(await apply(plain.next, [set(6, 3, null, { expect: 60 })]));
    const o = applied(
      await apply(styled.next, [
        {
          op: "set_cells",
          items: [
            { at: range(3, 2), value: 5, expect: 3 },
            { at: range(3, 3), value: 40, expect: 30 },
            { at: range(6, 3), value: 70 },
          ],
        },
      ]),
    );
    const xf = (b: Book, r: number, c: number) => b.model.sheets[0]?.cells.get(r, c)?.xf;
    const before = reopen(styled.next.doc);
    const after = reopen(o.next.doc);
    expect([xf(before, 3, 3), xf(before, 6, 3)]).toEqual([0, 0]);
    expect([xf(after, 3, 2), xf(after, 3, 3), xf(after, 6, 3)]).toEqual([
      xf(before, 3, 2),
      0,
      xf(before, 2, 3),
    ]);
  });

  test("text that reads as a number becomes one in a number column; other text is refused", async () => {
    const o = applied(await apply(priced(), [set(3, 2, "1,200", { expect: 3 })]));
    expect(o.notes).toContainEqual({
      note: "number_from_text",
      at: "Items!B3",
      from: "1,200",
      to: 1200,
    });
    expect(code(await apply(priced(), [set(3, 2, "many", { expect: 3 })]))).toBe("type_mismatch");
    expect(code(await apply(priced(), [set(3, 2, { text: "many" }, { expect: 3 })]))).toBe(null);
  });

  test("a write into one inner cell of a merge goes to its top-left; a range across part of it is refused", async () => {
    const b = priced(
      {},
      [row(9, [["A9", "<v>1</v>"]])],
      '<mergeCells count="1"><mergeCell ref="A9:C9"/></mergeCells>',
    );
    const o = applied(await apply(b, [set(9, 2, 5, { expect: 1 })]));
    expect(o.notes).toContainEqual({
      note: "merged_anchor",
      from: "Items!B9",
      to: "Items!A9",
      merge: "Items!A9:C9",
    });
    const r = await apply(b, [{ op: "set_cells", items: [{ at: range(9, 2, 9, 4), value: 1 }] }]);
    expect(code(r)).toBe("in_merged_cell");
  });

  test("formulas are checked: an unknown function, an unknown name, a new spill, a range where one value goes, a cycle", async () => {
    const codes = await Promise.all(
      ["=SUMM(B2:B6)", "=Rate*2", "=SORT(B2:B6)", "=B2:B6*2", "=H9+1"].map(async (f, i) =>
        code(await apply(priced(), [set(9, 8, i === 4 ? "=H9+1" : f)])),
      ),
    );
    expect(codes).toEqual([
      "function_unknown",
      "name_unknown",
      "unsupported_in_v1",
      "formula_invalid",
      "circular_reference",
    ]);
  });

  test("a formula that names its own cell only for its place, as a running count's ROWS(H$9:H9), is no cycle", async () => {
    const counts = await apply(priced(), [set(9, 8, "=ROWS(H$9:H9)+COLUMNS($A9:H9)")]);
    const reads = await apply(priced(), [set(9, 8, "=ROWS(H$9:H9)+H9")]);
    expect([code(counts), code(reads)]).toEqual([null, "circular_reference"]);
  });

  test("a long list that counts its rows is no cycle, and a cycle through a long chain is found", async () => {
    // Each row of J counts the rows down to it, so each reads the rows above: too slow to check cell by cell.
    const rows = 1_000;
    const fill = (col: number, formula: string): SheetCellOp => ({
      op: "fill",
      fills: [{ range: range(9, col, 8 + rows, col), formula }],
    });
    const ctx = context({ expectOptional: true });
    const list = await apply(priced(), [fill(10, "=ROWS(J$9:J9)*2")], ctx);
    const chain = await apply(priced(), [fill(11, "=K10+1"), set(9 + rows, 11, "=K9")], ctx);
    expect([code(list), code(chain)]).toEqual([null, "circular_reference"]);
  });

  test("a lower-case function is repaired, and the formula lands with its prefix-free input", async () => {
    const o = applied(
      await apply(priced(), [set(9, 8, "=sum(B2:B6)")], context({}, scripted({ "1!H9": num(20) }))),
    );
    expect([
      o.notes.some((n) => n.note === "function_case"),
      reopen(o.next.doc).model.sheets[0]?.cells.get(9, 8)?.input,
    ]).toEqual([true, { kind: "formula", text: "=SUM(B2:B6)" }]);
  });
});

describe("read-only cells", () => {
  test("a legacy array over more than one cell refuses a write into any of its cells", async () => {
    const b = priced({}, [
      row(10, [["F10", '<f t="array" ref="F10:F11">B2:B3*2</f><v>4</v>']]),
      row(11, [["F11", "<v>6</v>"]]),
    ]);
    const r = reason(await apply(b, [set(11, 6, 1, { expect: 6 })]), "read_only_cell");
    expect([r.why, r.owner]).toEqual(["array", "Items!F10:F11"]);
  });
});

describe("fill and format", () => {
  test("a fill over content refuses until the content is listed in overwrites", async () => {
    const b = priced({}, [row(8, [["E8", "<v>9</v>"]])]);
    const fill = (overwrites: boolean): SheetCellOp => ({
      op: "fill",
      fills: [
        {
          range: range(8, 5, 9, 5),
          formula: "=B8+1",
          ...(overwrites ? { overwrites: [at(8, 5)] } : {}),
        },
      ],
    });
    expect(code(await apply(b, [fill(false)], context({ expectOptional: true })))).toBe(
      "fill_would_overwrite",
    );
    const o = applied(await apply(b, [fill(true)], context({ expectOptional: true })));
    expect(o.cells.map((c) => c.after.formula)).toEqual(["=B8+1", "=B9+1"]);
  });

  test("a format appends one xf, and the same format on another cell reuses it", async () => {
    const props: SheetCellOp = {
      op: "format",
      targets: [{ range: range(2, 2, 3, 2), props: { bold: true, numberFormat: "0.00" } }],
    };
    const o = applied(await apply(priced(), [props]));
    const xfs = o.effect.cells.map((c) => c.xf);
    expect([xfs[0], xfs[0] === xfs[1], xfs[0] !== 0]).toEqual([2, true, true]);
    const again = applied(
      await apply(o.next, [
        {
          op: "format",
          targets: [{ range: range(4, 2), props: { bold: true, numberFormat: "0.00" } }],
        },
      ]),
    );
    expect(again.effect.cells[0]?.xf).toBe(2);
  });

  test("style names a class; a class the draft lacks is refused", async () => {
    const r = await apply(priced(), [
      { op: "format", targets: [{ range: range(2, 2), style: "S99" as StyleClassId }] },
    ]);
    expect(code(r)).toBe("style_not_found");
  });
});

describe("sheets", () => {
  test("a new sheet lands after the one named, with its part, relationship and content type", async () => {
    const o = applied(
      await apply(priced(), [{ op: "add_sheet", name: "Plan", after: 1 as SheetKey }]),
    );
    const back = reopen(o.next.doc);
    expect(back.model.sheets.map((s) => s.name)).toEqual(["Items", "Plan", "Notes"]);
    expect(packageParts(o.next.doc).some((p) => p.name === "/xl/worksheets/sheet3.xml")).toBe(true);
  });

  test("a sheet name is checked, and the last visible sheet stays visible", async () => {
    const names = await Promise.all(
      ["Items", "a:b", "History", "x".repeat(32)].map(async (name) => {
        const r = await apply(priced(), [{ op: "add_sheet", name, after: null }]);
        return r.ok || r.reason.code !== "sheet_name_invalid" ? null : r.reason.why;
      }),
    );
    expect(names).toEqual(["taken", "bad_character", "reserved", "too_long"]);
    const hidden = applied(await apply(priced(), [{ op: "hide_sheet", sheet: 2 as SheetKey }]));
    expect(code(await apply(hidden.next, [{ op: "hide_sheet", sheet: 1 as SheetKey }]))).toBe(
      "last_visible_sheet",
    );
    const back = applied(await apply(hidden.next, [{ op: "unhide_sheet", sheet: 2 as SheetKey }]));
    expect(reopen(back.next.doc).model.sheets.map((s) => s.state)).toEqual(["visible", "visible"]);
  });

  test("hiding the active tab hands it, with tabSelected, to the next visible sheet", async () => {
    const view = (on: boolean) =>
      `<sheetViews><sheetView${on ? ' tabSelected="1"' : ""} workbookViewId="0"/></sheetViews>${sheetData()}`;
    const b = withActiveTab(
      book({
        sheets: [
          { name: "Items", body: view(true) },
          { name: "Notes", body: view(false), state: "hidden" },
          { name: "Plan", body: view(false) },
        ],
      }),
      0,
    );
    const o = applied(await apply(b, [{ op: "hide_sheet", sheet: 1 as SheetKey }]));
    const text = (part: string) => {
      const r = partXml(o.next.doc, part);
      return r?.ok === true ? r.xml.text : "";
    };
    expect([
      /activeTab="(\d+)"/u.exec(text("/xl/workbook.xml"))?.[1],
      text("/xl/worksheets/sheet1.xml").includes("tabSelected"),
      text("/xl/worksheets/sheet3.xml").includes('tabSelected="1"'),
    ]).toEqual(["2", false, true]);
  });
});

describe("the writer's side effects", () => {
  test("writing one member of a shared group gives every member its own formula, with the same inputs", async () => {
    const o = applied(
      await apply(
        priced(),
        [set(4, 4, "=B4*C4+1", { expect: 160 })],
        context({}, scripted({ "1!D4": num(161) })),
      ),
    );
    const back = reopen(o.next.doc);
    const d = (r: number) => back.model.sheets[0]?.cells.get(r, 4)?.formula;
    expect([d(2)?.storage, d(3)?.storage, d(3)?.stored, d(4)?.stored]).toEqual([
      "plain",
      "plain",
      "B3*C3",
      "B4*C4+1",
    ]);
    expect(verifySheetEffect(priced(), back, o.effect, o.engine)).toEqual([]);
  });

  test("a calculation chain is dropped when a formula cell is added, with its relationship and override", async () => {
    const chain =
      '<?xml version="1.0"?><calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="D7" i="1"/></calcChain>';
    const b = priced({
      parts: {
        "xl/calcChain.xml": {
          contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml",
          text: chain,
        },
      },
      bookRels: [{ id: "rIdC", type: "calcChain", target: "calcChain.xml" }],
    });
    const o = applied(
      await apply(b, [set(9, 8, "=1+2")], context({}, scripted({ "1!H9": num(3) }))),
    );
    expect([
      o.notes.some((n) => n.note === "calc_chain_removed"),
      packageParts(o.next.doc).some((p) => p.name === "/xl/calcChain.xml"),
    ]).toEqual([true, false]);
    const kept = applied(await apply(b, [set(3, 2, 4, { expect: 3 })]));
    expect(packageParts(kept.next.doc).some((p) => p.name === "/xl/calcChain.xml")).toBe(true);
  });

  test("a workbook with no shared-string part gets its new text inline, and still no shared-string part", async () => {
    const inline = (ref: string, s: string) =>
      [ref, `<is><t>${s}</t></is>`, 't="inlineStr"'] as const;
    const b = sheet([
      row(1, [inline("A1", "Item")]),
      row(2, [inline("A2", "x2"), ["B2", "<v>2</v>"]]),
    ]);
    const o = applied(await apply(b, [set(3, 1, "x3")]));
    const back = reopen(o.next.doc);
    const part = partXml(back.doc, "/xl/worksheets/sheet1.xml");
    expect([
      back.model.sheets[0]?.cells.get(3, 1)?.input,
      packageParts(back.doc).some((p) => p.name.toLowerCase().includes("sharedstrings")),
      part?.ok === true && /<c r="A3"[^>]*t="inlineStr"/u.test(part.xml.text),
    ]).toEqual([{ kind: "text", s: "x3" }, false, true]);
    expect(verifySheetEffect(b, back, o.effect, o.engine)).toEqual([]);
  });
});
