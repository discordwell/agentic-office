import { describe, expect, test } from "vitest";
import type { Calculator, RecalcFacts, Trust } from "@agentic-office/contracts";
import type { CellAt, SheetKey } from "@agentic-office/types";
import { recalculate, type BatchRecalc } from "./index.ts";
import { book, failing, num, row, scripted, sheet, sheetData } from "./fixtures/calc.fixture.ts";

const at = (sheetKey: number, r: number, c: number): CellAt => ({
  sheet: sheetKey as SheetKey,
  row: r,
  col: c,
});

function run(
  b: ReturnType<typeof sheet>,
  set: readonly CellAt[],
  calculator: Calculator,
  trust: (at: CellAt) => Trust | undefined = () => "agrees",
): Promise<BatchRecalc> {
  return recalculate({
    doc: b.doc,
    model: b.model,
    set,
    rewritten: [],
    trustAt: trust,
    baseFlag: false,
    calculator,
    deadlineMs: 3_000,
    today: "2026-11-23",
  });
}

const ran = (f: RecalcFacts): Extract<RecalcFacts, { ran: true }> => {
  if (!f.ran) throw new Error(`the batch did not run: ${f.why}`);
  return f;
};

describe("a batch's values and its receipt facts", () => {
  test("an affected formula takes the engine's value and an unaffected one keeps its own", async () => {
    const b = sheet([
      row(1, [
        ["A1", "<v>5</v>"],
        ["B1", "<f>A1*2</f><v>2</v>"],
        ["C1", "<f>Z1+1</f><v>7</v>"],
      ]),
    ]);
    const r = await run(b, [at(1, 1, 1)], scripted({ "1!B1": num(10), "1!C1": num(1) }));
    const sheet1 = r.edits.find((e) => e.part === "/xl/worksheets/sheet1.xml");
    expect([
      sheet1 !== undefined &&
        "text" in sheet1 &&
        sheet1.text.includes('<c r="B1"><f>A1*2</f><v>10</v></c>'),
      sheet1 !== undefined &&
        "text" in sheet1 &&
        sheet1.text.includes('<c r="C1"><f>Z1+1</f><v>7</v></c>'),
      r.recalculated,
      r.fullCalcOnLoad,
    ]).toEqual([true, true, [at(1, 1, 2)], false]);
  });

  test("changes downstream are counted without the batch's own cells, other sheets first, then the largest", async () => {
    const b = book({
      sheets: [
        {
          name: "S",
          body: sheetData(
            row(1, [
              ["A1", "<v>2</v>"],
              ["B1", "<f>A1</f><v>1</v>"],
              ["C1", "<f>A1*100</f><v>100</v>"],
              ["D1", "<f>A1*3</f>"],
            ]),
          ),
        },
        { name: "T", body: sheetData(row(1, [["A1", "<f>S!A1+1</f><v>2</v>"]])) },
      ],
    });
    const engine = scripted({ "1!B1": num(2), "1!C1": num(200), "1!D1": num(6), "2!A1": num(3) });
    const f = ran((await run(b, [at(1, 1, 1), at(1, 1, 4)], engine)).facts);
    expect([f.changed, f.bySheet, f.top.map((t) => `${t.at} ${t.before} → ${t.after}`)]).toEqual([
      3,
      [
        { sheet: "S", cells: 2 },
        { sheet: "T", cells: 1 },
      ],
      ["T!A1 2 → 3", "S!B1 1 → 2", "S!C1 100 → 200"],
    ]);
  });

  test("a cell that reads a cell not computed is not computed, and neither are its spill members", async () => {
    const b = sheet([
      row(1, [
        ["A1", "<v>1</v>"],
        ["B1", "<f>A1+1</f><v>99</v>"],
        ["C1", '<f t="array" ref="C1:C2">B1*{1;2}</f><v>198</v>', 'cm="1"'],
      ]),
      row(2, [["C2", "<v>396</v>"]]),
    ]);
    const engine = scripted({ "1!B1": num(2), "1!C1": num(2), "1!C2": num(4) });
    const trust = (c: CellAt): Trust => (c.col === 2 ? "unsupported" : "agrees");
    const r = await run(b, [at(1, 1, 1)], engine, trust);
    expect([
      ran(r.facts)
        .notComputed.map((n) => `${n.at} ${n.why}`)
        .toSorted(),
      r.fullCalcOnLoad,
    ]).toEqual([
      ["S!B1 engine_lacks", "S!C1 depends_on_not_computed", "S!C2 depends_on_not_computed"],
      true,
    ]);
  });

  test("a formula the batch reaches takes the engine's value though the engine worked its stored one out otherwise at open, and is named", async () => {
    const b = sheet([
      row(1, [
        ["A1", "<v>1</v>"],
        ["B1", "<f>A1+1</f><v>99</v>"],
        ["C1", "<f>B1*2</f><v>198</v>"],
      ]),
    ]);
    const engine = scripted({ "1!B1": num(2), "1!C1": num(4) });
    const trust = (c: CellAt): Trust => (c.col === 2 ? "disagrees" : "agrees");
    const r = await run(b, [at(1, 1, 1)], engine, trust);
    const sheet1 = r.edits.find((e) => e.part === "/xl/worksheets/sheet1.xml");
    const text = sheet1 !== undefined && "text" in sheet1 ? sheet1.text : "";
    expect([
      text.includes('<c r="B1"><f>A1+1</f><v>2</v></c>'),
      text.includes('<c r="C1"><f>B1*2</f><v>4</v></c>'),
      ran(r.facts).notComputed,
      ran(r.facts).differed,
      r.fullCalcOnLoad,
    ]).toEqual([true, true, [], [{ at: "S!B1", stored: "99" }], true]);
  });

  test("a spill the engine grew past its ref leaves the anchor and members not computed", async () => {
    const b = sheet([
      row(1, [
        ["A1", "<v>1</v>"],
        [
          "C1",
          '<f t="array" ref="C1:C2">_xlfn._xlws.FILTER(A1:A3,A1:A3&gt;1)</f><v>2</v>',
          'cm="1"',
        ],
      ]),
      row(2, [
        ["A2", "<v>2</v>"],
        ["C2", "<v>3</v>"],
      ]),
      row(3, [["A3", "<v>3</v>"]]),
    ]);
    const engine = scripted({ "1!C1": num(5), "1!C2": num(2), "1!C3": num(3) });
    const f = ran((await run(b, [at(1, 1, 1)], engine)).facts);
    expect(f.notComputed.map((n) => `${n.at} ${n.why}`).toSorted()).toEqual([
      "S!C1 spill_resized",
      "S!C2 spill_resized",
    ]);
  });

  test("a dynamic array of one cell that the engine spilled is not computed", async () => {
    const b = sheet([
      row(1, [
        ["A1", "<v>1</v>"],
        ["C1", '<f t="array" ref="C1">_xlfn._xlws.FILTER(A1:A2,A1:A2&gt;1)</f><v>2</v>', 'cm="1"'],
      ]),
      row(2, [["A2", "<v>2</v>"]]),
    ]);
    const f = ran(
      (await run(b, [at(1, 1, 1)], scripted({ "1!C1": num(5), "1!C2": num(2) }))).facts,
    );
    expect(f.notComputed.map((n) => `${n.at} ${n.why}`)).toEqual(["S!C1 spill_resized"]);
  });

  test("a new #DIV/0! is listed with the cell it divides by", async () => {
    const b = sheet([
      row(1, [
        ["A1", "<v>0</v>"],
        ["B1", "<f>10/A1</f><v>5</v>"],
      ]),
    ]);
    const f = ran(
      (await run(b, [at(1, 1, 1)], scripted({ "1!B1": { kind: "error", e: "#DIV/0!" } }))).facts,
    );
    expect(f.newErrors).toEqual([
      { at: "S!B1", error: "#DIV/0!", formula: "=10/A1", cause: "S!A1" },
    ]);
  });

  test("an evaluation past its deadline writes no value and says how many it blanked", async () => {
    const b = sheet([
      row(1, [
        ["A1", "<v>1</v>"],
        ["B1", "<f>A1+1</f><v>2</v>"],
        ["C1", "<f>B1+1</f><v>3</v>"],
      ]),
    ]);
    const r = await run(b, [at(1, 1, 1)], failing("deadline"));
    expect([r.facts.ran, r.facts.ran ? 0 : r.facts.blanked, r.fullCalcOnLoad]).toEqual([
      false,
      2,
      true,
    ]);
  });
});
