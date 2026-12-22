// FUNCTION_CATALOG against IronCalc 0.9.1's public Function enum, committed with its provenance in fixtures/sheet/:
// every name of the enum is in the catalog and computed by the engine, each array-capable one is flagged, and the
// common functions of PINNED take the arguments their pages give, of the kinds Excel's table gives.
import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { argKind, FUNCTION_CATALOG, type FunctionEntry } from "./functions.ts";

const ENUM = readFileSync(
  new URL("../../fixtures/sheet/ironcalc-0.9.1-functions.tsv", import.meta.url),
  "utf8",
)
  .trim()
  .split("\n")
  .map((line) => line.split("\t") as [string, string]);

const ARRAY_CAPABLE = new Set(
  [
    "FILTER SORT SORTBY UNIQUE SEQUENCE RANDARRAY XLOOKUP XMATCH TEXTSPLIT VSTACK HSTACK TOCOL TOROW",
    "WRAPCOLS WRAPROWS TAKE DROP EXPAND CHOOSECOLS CHOOSEROWS MAKEARRAY MAP BYROW BYCOL SCAN REDUCE",
    "LAMBDA LET GROUPBY PIVOTBY TRIMRANGE REGEXEXTRACT STOCKHISTORY ANCHORARRAY",
  ]
    .join(" ")
    .split(" "),
);

/** Every function added after Excel 2007 as a file holds its name, [MS-XLSX] 2.2.3: four of them take no prefix. */
const LATER = new Map(
  readFileSync(new URL("../../fixtures/sheet/ms-xlsx-later-functions.txt", import.meta.url), "utf8")
    .trim()
    .split("\n")
    .map((held) => [held.replace(/^_xlfn\.(?:_xlws\.)?/u, ""), held] as const),
);

/** Functions added after that list was written, which Excel stores with the prefix. */
const NEWER = [
  "ARRAYTOTEXT DETECTLANGUAGE ENCODEURL GROUPBY IMAGE PERCENTOF PIVOTBY REGEXEXTRACT REGEXREPLACE REGEXTEST",
  "STOCKHISTORY TRANSLATE TRIMRANGE VALUETOTEXT XMATCH",
].flatMap((line) => line.split(" "));

/** Names on the list that no person types into a cell. */
const NOT_TYPED = ["PY", "FIELDVALUE", "PQSOURCE", "PYTHON_STR", "PYTHON_TYPE", "PYTHON_TYPENAME", "QUERYSTRING"];

/**
 * Common functions as "required kinds": the required count and the repeats ("+": the call goes on in the same
 * pattern) from Microsoft's syntax pages; each kind from Excel's function table, a for the reference or array class
 * and v for the value class. Written from those sources, not from the rows.
 */
const PINNED = new Map<string, string>([
  ["SUM", "1 aaaa+"],
  ["SUMIF", "2 ava"],
  ["SUMIFS", "3 aavavav+"],
  ["SUMPRODUCT", "1 aaa+"],
  ["COUNT", "1 aaa+"],
  ["COUNTA", "1 aaa+"],
  ["COUNTBLANK", "1 a"],
  ["COUNTIF", "2 av"],
  ["COUNTIFS", "2 avavav+"],
  ["AVERAGE", "1 aaa+"],
  ["AVERAGEIF", "2 ava"],
  ["AVERAGEIFS", "3 aavavav+"],
  ["MAX", "1 aaa+"],
  ["MIN", "1 aaa+"],
  ["MAXA", "1 aaa+"],
  ["MINA", "1 aaa+"],
  ["MAXIFS", "3 aavavav+"],
  ["MINIFS", "3 aavavav+"],
  ["MEDIAN", "1 aa+"],
  ["STDEV", "1 aa+"],
  ["LARGE", "2 av"],
  ["SMALL", "2 av"],
  ["RANK", "2 vav"],
  ["SUBTOTAL", "2 vaa+"],
  ["IF", "2 vaa"],
  ["IFS", "2 vvvvvv+"],
  ["SWITCH", "3 vvvvv+"],
  ["IFERROR", "2 vv"],
  ["AND", "1 aaa+"],
  ["OR", "1 aaa+"],
  ["NOT", "1 v"],
  ["CHOOSE", "2 vaaa+"],
  ["VLOOKUP", "3 vaav"],
  ["HLOOKUP", "3 vaav"],
  ["LOOKUP", "2 vaa"],
  ["MATCH", "2 vaa"],
  ["INDEX", "2 avvv"],
  ["OFFSET", "3 avvvv"],
  ["XLOOKUP", "3 vaavvv"],
  ["FILTER", "2 aav"],
  ["ROWS", "1 a"],
  ["ROUND", "2 vv"],
  ["ABS", "1 v"],
  ["LEFT", "1 vv"],
  ["RIGHT", "1 vv"],
  ["MID", "3 vvv"],
  ["FIND", "2 vvv"],
  ["SEARCH", "2 vvv"],
  ["SUBSTITUTE", "3 vvvv"],
  ["TEXT", "2 vv"],
  ["CONCATENATE", "1 vvv+"],
  ["TEXTJOIN", "3 vvaa+"],
  ["DATE", "3 vvv"],
  ["EDATE", "2 vv"],
  ["EOMONTH", "2 vv"],
  ["NETWORKDAYS", "2 vva"],
  ["NPV", "2 vaa+"],
  ["IRR", "1 av"],
  ["PMT", "3 vvvvv"],
]);

/** The entry's reading in PINNED's form, over as many arguments as `pinned` names. */
function reading(entry: FunctionEntry, pinned: string): string {
  const kinds = (pinned.split(" ")[1] ?? "").replace("+", "");
  const read = Array.from(
    { length: kinds.length },
    (_, i) => argKind(entry, i)?.charAt(0) ?? "-",
  ).join("");
  const more = argKind(entry, kinds.length) === null ? "" : "+";
  return `${entry.args.filter((a) => !a.optional).length} ${read}${more}`;
}

describe("FUNCTION_CATALOG", () => {
  it("the enum list holds IronCalc 0.9.1's 497 functions, among them every pinned one", () => {
    expect(ENUM).toHaveLength(497);
    const names = new Set(ENUM.map(([, name]) => name));
    expect([...PINNED.keys()].filter((name) => !names.has(name))).toEqual([]);
  });

  it.each(ENUM)("Function::%s, %s, is computed by the engine, flagged and typed", (_, name) => {
    const entry = FUNCTION_CATALOG.functions.get(name);
    if (entry === undefined) throw new Error(`no catalog entry ${name}`);
    expect(entry.engine).toBe(true);
    expect(entry.arrayCapable).toBe(ARRAY_CAPABLE.has(name));
    expect(FUNCTION_CATALOG.arrayCapable.has(name)).toBe(ARRAY_CAPABLE.has(name));
    const pinned = PINNED.get(name) ?? null;
    expect(pinned === null ? null : reading(entry, pinned)).toBe(pinned);
  });

  it("a function Excel has and IronCalc lacks is in the catalog, not computed", () => {
    for (const name of ["GETPIVOTDATA", "CUBEVALUE", "WEBSERVICE", "AGGREGATE"])
      expect(FUNCTION_CATALOG.functions.get(name)?.engine, `catalog entry ${name}`).toBe(false);
  });

  it("names the file prefix of a function added after Excel 2007, and none for an older one", () => {
    const prefix = (name: string) => FUNCTION_CATALOG.functions.get(name)?.prefix;
    expect([prefix("XLOOKUP"), prefix("IFS"), prefix("STDEV.S")]).toEqual([
      "_xlfn.",
      "_xlfn.",
      "_xlfn.",
    ]);
    expect([prefix("FILTER"), prefix("SORT")]).toEqual(["_xlfn._xlws.", "_xlfn._xlws."]);
    expect([prefix("SUM"), prefix("VLOOKUP"), prefix("CEILING")]).toEqual([null, null, null]);
  });

  it("gives each function the name [MS-XLSX] lists for it, and a prefix to no other", () => {
    const entries = [...FUNCTION_CATALOG.functions].map(([name, f]) => [name, `${f.prefix ?? ""}${name}`] as const);
    expect(entries.filter(([name, held]) => LATER.has(name) && LATER.get(name) !== held)).toEqual([]);
    const other = entries.filter(([name, held]) => name !== held && !LATER.has(name));
    expect(other.map(([name]) => name).sort()).toEqual([...NEWER].sort());
    const missing = [...LATER.keys()].filter((name) => !FUNCTION_CATALOG.functions.has(name));
    expect(missing.sort()).toEqual([...NOT_TYPED].sort());
  });

  it("lists the features a recalculation may get wrong, and the volatile functions", () => {
    expect(FUNCTION_CATALOG.riskyFeatures.map((r) => r.feature)).toContain(
      "precision_as_displayed",
    );
    for (const name of ["NOW", "TODAY", "RAND", "RANDBETWEEN", "CELL", "INFO"])
      expect(FUNCTION_CATALOG.functions.get(name)?.volatile, `catalog entry ${name}`).toBe(
        "environment",
      );
    for (const name of ["OFFSET", "INDIRECT"])
      expect(FUNCTION_CATALOG.functions.get(name)?.volatile, `catalog entry ${name}`).toBe(
        "indirect",
      );
  });
});
