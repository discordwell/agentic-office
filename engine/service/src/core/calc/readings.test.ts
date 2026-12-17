// A formula that reads a range's texts as numbers is left for Excel where its range, whole rows or whole columns reach
// a text IronCalc may read otherwise than Excel, and keeps the engine's value where they reach none.
import { describe, expect, test } from "vitest";
import { num, row, scripted, sheet } from "./fixtures/calc.fixture.ts";
import { evaluateBook } from "./readings.ts";

const FORMULAS: readonly (readonly [string, string])[] = [
  ["E10", "SUMPRODUCT(C1:C9*1)"],
  ["F10", "SUMPRODUCT(D1:D9*1)"],
  ["G10", "SUMPRODUCT(B1:D9*1)"],
  ["H10", "SUMPRODUCT(C:C*1)"],
  ["I10", "SUMPRODUCT(B:B*1)"],
  ["J10", "SUMPRODUCT(4:6*1)"],
  ["K10", "SUMPRODUCT(7:9*1)"],
];

describe("a formula that reads a range as numbers", () => {
  test("is left for Excel where its range reaches a text with a digit, and keeps its value where it does not", async () => {
    const b = sheet([
      row(5, [["C5", "<is><t>7:00pm</t></is>", 't="inlineStr"']]),
      row(
        10,
        FORMULAS.map(([at, f]) => [at, `<f>${f}</f>`] as const),
      ),
    ]);
    const values = Object.fromEntries(FORMULAS.map(([at]) => [`1!${at}`, num(1)]));
    const { outcome: o } = await evaluateBook(scripted(values), b.doc, b.model, 3_000);
    if (!o.ok) throw new Error(o.detail);
    expect({
      left: [...o.unsupported.keys()].sort(),
      kept: [...o.values.keys()].filter((k) => !o.unsupported.has(k)).sort(),
    }).toEqual({
      left: ["1!E10", "1!G10", "1!H10", "1!J10"],
      kept: ["1!F10", "1!I10", "1!K10"],
    });
  });
});
