// The catalogue of Excel's functions against lists that others published, in fixtures/sheet/: which of them the engine works out, how a file holds
// a name younger than Excel 2007, and the arguments of the common ones as Microsoft's pages give them.
import { readFileSync } from "node:fs";
import { expect, test } from "vitest";
import { argKind, FUNCTION_CATALOG, type FunctionEntry } from "./functions.ts";

const lines = (name: string): string[] => readFileSync(new URL(`../../fixtures/sheet/${name}`, import.meta.url), "utf8").trim().split("\n");
const words = (s: string): string[] => s.trim().split(/\s+/u);
const ENGINE = lines("ironcalc-0.9.1-functions.tsv").map((l) => l.split("\t")[1] ?? "");
const entry = (name: string): FunctionEntry | undefined => FUNCTION_CATALOG.functions.get(name);

test("the engine's functions are in the catalogue as worked out, those it lacks as not, and those that give a list are marked", () => {
  const lists = words(`FILTER SORT SORTBY UNIQUE SEQUENCE RANDARRAY XLOOKUP XMATCH TEXTSPLIT VSTACK HSTACK TOCOL TOROW WRAPCOLS WRAPROWS TAKE DROP EXPAND CHOOSECOLS CHOOSEROWS
    MAKEARRAY MAP BYROW BYCOL SCAN REDUCE LAMBDA LET GROUPBY PIVOTBY TRIMRANGE REGEXEXTRACT STOCKHISTORY ANCHORARRAY`);
  expect(ENGINE.filter((n) => entry(n)?.engine !== true)).toEqual([]);
  expect(ENGINE.filter((n) => entry(n)?.arrayCapable !== lists.includes(n) || FUNCTION_CATALOG.arrayCapable.has(n) !== lists.includes(n))).toEqual([]);
  expect(words("GETPIVOTDATA CUBEVALUE WEBSERVICE AGGREGATE").map((n) => entry(n)?.engine)).toEqual([false, false, false, false]);
});

test("a function's name is held in the file as [MS-XLSX] lists it, and an older one without a prefix", () => {
  const later = new Map(lines("ms-xlsx-later-functions.txt").map((held) => [held.replace(/^_xlfn\.(?:_xlws\.)?/u, ""), held] as const));
  const held = [...FUNCTION_CATALOG.functions].map(([name, f]) => [name, `${f.prefix ?? ""}${name}`] as const);
  expect(held.filter(([name, as]) => later.has(name) && later.get(name) !== as)).toEqual([]);
  // Younger than that list.
  const newer = words("ARRAYTOTEXT DETECTLANGUAGE ENCODEURL GROUPBY IMAGE PERCENTOF PIVOTBY REGEXEXTRACT REGEXREPLACE REGEXTEST STOCKHISTORY TRANSLATE TRIMRANGE VALUETOTEXT XMATCH");
  expect(held.filter(([name, as]) => name !== as && !later.has(name)).map(([name]) => name).sort()).toEqual(newer);
  const nobodyTypes = words("FIELDVALUE PQSOURCE PY PYTHON_STR PYTHON_TYPE PYTHON_TYPENAME QUERYSTRING");
  expect([...later.keys()].filter((name) => entry(name) === undefined).sort()).toEqual(nobodyTypes);
});

test("a common function takes the arguments its page gives: how many it needs, which take a range (a) and which a value (v), and whether they go on", () => {
  const pages = `SUM 1 aaaa+ SUMIF 2 ava SUMIFS 3 aavavav+ SUMPRODUCT 1 aaa+ COUNT 1 aaa+ COUNTA 1 aaa+ COUNTBLANK 1 a COUNTIF 2 av COUNTIFS 2 avavav+ AVERAGE 1 aaa+ AVERAGEIF 2 ava AVERAGEIFS 3 aavavav+
    MAX 1 aaa+ MAXIFS 3 aavavav+ MEDIAN 1 aa+ LARGE 2 av RANK 2 vav SUBTOTAL 2 vaa+ IF 2 vaa IFS 2 vvvvvv+ SWITCH 3 vvvvv+ IFERROR 2 vv AND 1 aaa+ NOT 1 v CHOOSE 2 vaaa+ VLOOKUP 3 vaav LOOKUP 2 vaa
    MATCH 2 vaa INDEX 2 avvv OFFSET 3 avvvv XLOOKUP 3 vaavvv FILTER 2 aav ROWS 1 a ROUND 2 vv LEFT 1 vv MID 3 vvv SUBSTITUTE 3 vvvv TEXT 2 vv TEXTJOIN 3 vvaa+ DATE 3 vvv NETWORKDAYS 2 vva NPV 2 vaa+ IRR 1 av PMT 3 vvvvv`;
  const given = words(pages);
  for (let k = 0; k < given.length; k += 3) {
    const [name = "", needs = "", kinds = ""] = given.slice(k, k + 3);
    const e = entry(name)!, n = kinds.replace("+", "").length;
    const read = Array.from({ length: n }, (_, i) => argKind(e, i)?.charAt(0) ?? "-").join("");
    expect([name, e.args.filter((a) => !a.optional).length, `${read}${argKind(e, n) === null ? "" : "+"}`]).toEqual([name, Number(needs), kinds]);
  }
});

test("a function whose value may change with no cell it names is marked so", () => {
  expect(words("NOW TODAY RAND RANDBETWEEN CELL INFO").filter((n) => entry(n)?.volatile !== "environment")).toEqual([]);
  expect(words("OFFSET INDIRECT").filter((n) => entry(n)?.volatile !== "indirect")).toEqual([]);
});
