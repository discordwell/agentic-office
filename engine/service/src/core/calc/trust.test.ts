// What each formula's stored result is worth when a workbook is opened: checked against one worked out anew.
import { expect, test } from "vitest";
import type { Calculator, Trust } from "@agentic-office/contracts";
import { checkAtOpen } from "./index.ts";
import { failing, num, row, scripted, sheet, text, type Book } from "./fixtures/calc.fixture.ts";

const trust = async (b: Book, engine: Calculator, ...at: string[]): Promise<(Trust | undefined)[]> => {
  const r = await checkAtOpen(b.doc, b.model, engine);
  return at.map((a) => r.trust.get(`1!${a}`));
};

test("a result is worth the first of these that holds: from another file, not to be worked out, doubtful, of the day, missing, wrong, right", async () => {
  // Each formula fits its own and the next.
  const formulas: readonly [string, string | null, Trust][] = [
    ["[1]R!B2&amp;BAHTTEXT(1)", "x", "external"], ['BAHTTEXT(1)&amp;TEXT(A1,"[$-409]mmmm")', "x", "unsupported"], ['TEXT(TODAY(),"[$-409]mmmm")', "May", "risky_feature"],
    ["TODAY()", null, "volatile_env"], ["A1+1", null, "no_cache"], ["A1+1", "3", "disagrees"], ["A1+1", "2", "agrees"],
  ];
  const at = formulas.map((_, k) => `B${k + 2}`);
  const b = sheet([row(1, [["A1", "<v>1</v>"]]), ...formulas.map(([f, v], k) => row(k + 2, [[at[k]!, `<f>${f}</f>${v === null ? "" : `<v>${v}</v>`}`, Number.isNaN(Number(v)) ? 't="str"' : ""]]))]);
  const engine = scripted({ "1!B2": text("x"), "1!B3": text("x"), "1!B4": text("May"), "1!B5": num(46000), "1!B6": num(2), "1!B7": num(2), "1!B8": num(2) });
  expect(await trust(b, engine, ...at)).toEqual(formulas.map(([, , t]) => t));
  expect(await trust(b, failing("deadline"), ...at)).toEqual(at.map(() => "not_checked"));
});

test("a function nobody here knows is not worked out, and neither is a name that is not there", async () => {
  const b = sheet([row(1, [["A1", "<f>MYADDIN(1)</f><v>4</v>"], ["B1", "<f>SUM(Rate)</f><v>5</v>"]])]);
  const name = { kind: "error", e: "#NAME?" } as const;
  expect(await trust(b, scripted({ "1!A1": name, "1!B1": name }), "A1", "B1")).toEqual(["unsupported", "unsupported"]);
});

test("what a workbook sets for all its sums counts: rounds of a circle, and figures as they are shown", async () => {
  const circle = [row(1, [["A1", "<f>A1+1</f><v>100</v>"]])], round = scripted({}, { circular: ["1!A1"] });
  expect(await trust(sheet(circle, { calcPr: 'iterate="1"' }), round, "A1")).toEqual(["risky_feature"]);
  expect(await trust(sheet(circle), round, "A1")).toEqual(["disagrees"]);
  const plain = [row(1, [["A1", "<v>1</v>"], ["B1", "<f>A1+1</f><v>2</v>"]])];
  expect(await trust(sheet(plain, { calcPr: 'fullPrecision="0"' }), scripted({ "1!B1": num(2) }), "B1")).toEqual(["risky_feature"]);
});

test("a list that a formula makes is wrong where one of its cells is", async () => {
  const b = sheet([row(1, [["A1", '<f t="array" ref="A1:A2">B1:B2*2</f><v>2</v>', 'cm="1"'], ["B1", "<v>1</v>"]]), row(2, [["A2", "<v>99</v>"], ["B2", "<v>2</v>"]])]);
  expect(await trust(b, scripted({ "1!A1": num(2), "1!A2": num(4) }), "A1")).toEqual(["disagrees"]);
});
