// A formula of ranges typed in a workbook's folder: one Excel works out over every cell of them only where it is entered
// as an array formula is stored so, over its one cell (<f t="array" ref="G2">), whether typed as it stands or in the
// braces Excel shows it in; one that a function takes whole by itself is a plain one. Which is which is by the class Excel
// gives each function's arguments. The values wanted are worked out here from the rows.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { columnLetters, parseA1 } from "@agentic-office/types";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

interface Skiff {
  readonly kind: string;
  readonly state: string;
  readonly oars: number;
  /** Null: the cell holds the error #N/A. */
  readonly tar: number | null;
}
const skiff = (kind: string, state: string, oars: number, tar: number | null): Skiff => ({ kind, state, oars, tar });
const SKIFFS: readonly Skiff[] = [
  skiff("Wherry", "moored", 4, 2.5),
  skiff("Punt", "adrift", 1, 1),
  skiff("Coble", "moored", 6, 3),
  skiff("Wherry", "adrift", 2, null),
  skiff("Dory", "adrift", 2, 8),
  skiff("Punt", "moored", 3, 1.5),
];
const sum = (xs: readonly number[]): number => xs.reduce((a, b) => a + b, 0);
const oars = (of: (b: Skiff) => boolean): number[] => SKIFFS.filter(of).map((b) => b.oars);
const moored = (b: Skiff): boolean => b.state === "moored";
const tar = SKIFFS.map((b) => b.tar ?? 0);

type Value = number | string;

/** Formulas that need to be entered as array formulas, with what Excel gives for each; null where ao stores none. */
const ARRAYS: readonly (readonly [string, Value | null])[] = [
  ["=SUM(C2:C7*C2:C7)", sum(SKIFFS.map((b) => b.oars ** 2))],
  ['=MAX(IF(B2:B7="moored",C2:C7))', Math.max(...oars(moored))],
  ['=ROUND(AVERAGE(IF(A2:A7="Wherry",C2:C7)),1)', 3],
  ['=INDEX(C2:C7,MATCH(1,(A2:A7="Punt")*(B2:B7="moored"),0))', 3],
  ['=TEXTJOIN(", ",TRUE,IF(B2:B7="adrift",A2:A7,""))', "Punt, Wherry, Dory"],
  ["=SUM(LEN(A2:A7))", sum(SKIFFS.map((b) => b.kind.length))],
  // Inside SUMPRODUCT, IF and IFERROR still take one cell of a range unless the formula is an array one.
  ["=SUMPRODUCT(IFERROR(D2:D7,0))", sum(tar)],
  ['=SUMPRODUCT(IF(B2:B7="moored",C2:C7,0))', sum(oars(moored))],
  // A text made of each cell and read as a number.
  ['=SUM(IFERROR(VALUE(SUBSTITUTE(B2:B7,"moored","1,5")),0))', null],
  ['=SUM(IFERROR(VALUE(SUBSTITUTE(B2:B7,"moored","15")),0))', 45],
  // A list a function gives, inside one that makes one value of it.
  ["=COUNTA(UNIQUE(A2:A7))", new Set(SKIFFS.map((b) => b.kind)).size],
  ['=SUM(FILTER(C2:C7,B2:B7="moored"))', sum(oars(moored))],
  ['=XLOOKUP(1,(A2:A7="Punt")*(B2:B7="moored"),C2:C7)', 3],
  ['=XLOOKUP("Dorymoored",A2:A7&B2:B7,C2:C7,"none")', "none"],
  ["=ROUND(PRODUCT(1+C2:C7/100)-1,6)", Math.round((SKIFFS.reduce((a, b) => a * (1 + b.oars / 100), 1) - 1) * 1e6) / 1e6],
  ['=SUM(LARGE(C2:C7,ROW(INDIRECT("1:"&C7))))', 13],
];

/** Formulas a function of which takes arrays by itself: LARGE and SMALL of AGGREGATE do, and SUMPRODUCT and INDEX. */
const PLAIN: readonly (readonly [string, Value])[] = [
  ['=SUMPRODUCT((B2:B7="moored")*C2:C7)', sum(oars(moored))],
  ['=MATCH(1,INDEX((A2:A7="Punt")*(B2:B7="moored"),0),0)', 6],
  ['=AGGREGATE(15,6,C2:C7/(B2:B7="moored"),2)', 4],
  ['=AGGREGATE(14,6,C2:C7/(B2:B7="moored"),1)', 6],
  ["=SUM(C2:C7,D2:D4)", sum(SKIFFS.map((b) => b.oars)) + 6.5],
];

/** The skiffs in A1:D7, with `more` put by the caller. */
function book(more?: (s: XSheet) => void): string {
  const s = new XSheet("Skiffs");
  s.line(1, 1, ["Skiff", "State", "Oars", "Tar"].map((v) => ({ v, s: "header" })));
  for (const [k, b] of SKIFFS.entries())
    s.line(k + 2, 1, [{ v: b.kind }, { v: b.state }, { v: b.oars }, b.tar === null ? { v: { error: "#N/A" } } : { v: b.tar }]);
  more?.(s);
  return bookFile("Skiffs.xlsx", [s]);
}

const sheetMd = (file: string): string => join(`${file}.ao`, "sheets/Skiffs.md");

/** The book with `lines` added to its sheet's file, saved. */
async function typed(lines: readonly string[], file = book()): Promise<{ file: string; text: string; exit: number }> {
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  writeFileSync(sheetMd(file), `${readFileSync(sheetMd(file), "utf8").trimEnd()}\n${lines.join("\n")}\n`);
  const saved = await runAo(["save", file], NO_RENDERER);
  return { file, text: saved.text, exit: saved.exit };
}

interface Held {
  readonly storage: string | null;
  readonly spill: string | null;
  readonly value: Value | null;
}
function held(file: string, ref: string): Held {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const at = parseA1(ref);
  if (!at.ok) throw new Error(ref);
  const c = m.model.sheets[0]?.cells.get(at.range.top, at.range.left);
  const v = c?.cached ?? null;
  const spill = c?.formula?.spill ?? null;
  return {
    storage: c?.formula?.storage ?? null,
    spill: spill === null ? null : `${spill.top}:${spill.left}:${spill.bottom}:${spill.right}`,
    value: v === null ? null : v.kind === "number" ? Math.round(v.n * 1e9) / 1e9 : v.kind === "text" ? v.s : v.kind,
  };
}

function sheetText(file: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  const read = opened.ok ? partXml(opened.doc, "/xl/worksheets/sheet1.xml") : undefined;
  if (read?.ok !== true) throw new Error("the sheet does not read");
  return read.xml.text;
}

describe("a formula of ranges typed in a cell", () => {
  it("is an array formula of its one cell where Excel needs it entered so, with its value", async () => {
    const { file, text, exit } = await typed(ARRAYS.map(([f], k) => `G${k + 2}: ${f}`));
    expect(exit, text).toBe(0);
    expect(ARRAYS.map(([f], k) => [f, held(file, `G${k + 2}`)])).toEqual(
      ARRAYS.map(([f, value], k) => [f, { storage: "array", spill: `${k + 2}:7:${k + 2}:7`, value }]),
    );
    expect(sheetText(file)).toContain('<f t="array" ref="G2">SUM(C2:C7*C2:C7)</f>');
  });

  it("is a plain one where a function takes the ranges whole by itself", async () => {
    const { file, text, exit } = await typed(PLAIN.map(([f], k) => `G${k + 2}: ${f}`));
    expect(exit, text).toBe(0);
    expect(PLAIN.map(([f], k) => [f, held(file, `G${k + 2}`)])).toEqual(
      PLAIN.map(([f, value]) => [f, { storage: "plain", spill: null, value }]),
    );
  });

  it("is read in the braces Excel shows, and the folder's line gives it back", async () => {
    const { file, text, exit } = await typed(["G2: {=SUM(C2:C7*D2:D2)}", "G3: {=SUM(C2:C7)}"]);
    expect(exit, text).toBe(0);
    expect(held(file, "G2")).toEqual({ storage: "array", spill: "2:7:2:7", value: sum(SKIFFS.map((b) => b.oars)) * 2.5 });
    expect(held(file, "G3")).toMatchObject({ storage: "plain", value: 18 });
    expect(readFileSync(sheetMd(file), "utf8")).toMatch(/=SUM\(C2:C7\*D2:D2\) → 45/u);
    // The line written again with another range is the formula changed.
    writeFileSync(sheetMd(file), readFileSync(sheetMd(file), "utf8").replace(/=SUM\(C2:C7\*D2:D2\) → 45/u, "{=SUM(C2:C4*D2:D2)}"));
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    expect(held(file, "G2")).toEqual({ storage: "array", spill: "2:7:2:7", value: 27.5 });
  });

  it("is one of its own in each row it is filled down, and in a row put in between", async () => {
    const fill = '=SUM(IF($A$2:$A$7=A2,$C$2:$C$7))';
    const of = (kind: string): number => sum(oars((b) => b.kind === kind));
    const { file, text, exit } = await typed([`E2:E7: ${fill}`]);
    expect(exit, text).toBe(0);
    for (const [k, b] of SKIFFS.entries())
      expect(held(file, `E${k + 2}`)).toEqual({ storage: "array", spill: `${k + 2}:5:${k + 2}:5`, value: of(b.kind) });
    const now = readFileSync(sheetMd(file), "utf8");
    writeFileSync(sheetMd(file), `${now.trimEnd()}\ninsert 1 row after 4\nA5: Dory\nB5: moored\nC5: 5\nD5: 2\n`);
    const again = await runAo(["save", file], NO_RENDERER);
    expect(again.exit, again.text).toBe(0);
    expect(held(file, "E5")).toEqual({ storage: "array", spill: "5:5:5:5", value: 7 });
    expect(held(file, "E8")).toEqual({ storage: "array", spill: "8:5:8:5", value: of("Punt") });
  });

  it.each<readonly [string, string, readonly (Value | null)[]]>([
    ["=UNIQUE(A2:A7)", "G2:G7", ["Wherry", "Punt", "Coble", "Dory", "", ""]],
    ['=FILTER(A2:A7,B2:B7="moored")', "G2:G7", ["Wherry", "Coble", "Punt", "", "", ""]],
    ["=SORT(C2:C7)", "G2:G7", [1, 2, 2, 3, 4, 6]],
    ["=SORT(C2:C7,1,-1)", "G2:G7", [6, 4, 3, 2, 2, 1]],
    ["=SEQUENCE(4)", "G2:G5", [1, 2, 3, 4]],
    ["=TRANSPOSE(A2:A7)", "G2:L2", SKIFFS.map((b) => b.kind)],
    ["=TRANSPOSE(A1:D1)", "G2:G5", ["Skiff", "State", "Oars", "Tar"]],
    ["=C2:C7*2", "G2:G7", SKIFFS.map((b) => b.oars * 2)],
    ["=COUNTIF(A2:A7,A2:A7)", "G2:G7", [2, 2, 1, 2, 1, 2]],
    ["=ROUND(C2:C7/SUM(C2:C7),2)", "G2:G7", SKIFFS.map((b) => Math.round((b.oars / 18) * 100) / 100)],
  ])("that fills several cells, %s, is refused with the line that gives them one a cell", async (formula, cells, values) => {
    const file = book();
    const first = await typed([`G2: ${formula}`], file);
    expect(first.exit).toBe(1);
    const line = new RegExp("`(" + cells + ": =[^`]+)`", "u").exec(first.text)?.[1];
    expect(line, first.text).toBeDefined();
    writeFileSync(sheetMd(file), readFileSync(sheetMd(file), "utf8").replace(`G2: ${formula}`, String(line)));
    const again = await runAo(["save", file], NO_RENDERER);
    expect(again.exit, again.text).toBe(0);
    const at = parseA1(cells);
    if (!at.ok) throw new Error(cells);
    const { top, left, right } = at.range;
    expect(values.map((_, k) => (right > left ? held(file, `${columnLetters(left + k)}${top}`) : held(file, `G${top + k}`)).value)).toEqual(values);
  });
});

describe("a text that looks like an array formula", () => {
  it("keeps its braces where the file holds it as text", async () => {
    const file = book((s) => s.put(9, 1, { v: "{=SUM(C2:C7)}" }));
    const { exit } = await typed(["A10: Coracle"], file);
    expect(exit).toBe(0);
    expect(readFileSync(sheetMd(file), "utf8")).toContain("'{=SUM(C2:C7)}");
    expect(held(file, "A9")).toEqual({ storage: null, spill: null, value: "{=SUM(C2:C7)}" });
  });
});

describe("a plain formula the book holds, which Excel works out for one cell of a range", () => {
  it("stores no value for all of them, and the receipt says what to write", async () => {
    const file = book((s) => {
      s.put(2, 7, { f: "SUMPRODUCT(IFERROR(D2:D7,0))", v: 2.5 });
      s.put(3, 7, { f: "SUMPRODUCT(D2:D4*2)", v: 13 });
    });
    const { text, exit } = await typed(["D3: 2"], file);
    expect(exit, text).toBe(0);
    expect([held(file, "G2").value, held(file, "G3").value]).toEqual([null, 15]);
    expect(text).toContain("write SUM in its place, as =SUM(IFERROR(B2:B9,0)), which a save enters as one");
  });
});
