// A made-up workbook of formulas LibreOffice lacks, as Excel stores them: each with the value Excel worked out.
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";

/**
 * One sheet, "Dowels": four parts and their counts in A2:B5; D2 a FILTER spilling to E3; G2 a SEQUENCE down to G5; B7 a
 * CONCAT of UNIQUE, a text; B8 an XLOOKUP that stores #N/A; B9 an XLOOKUP that stores no value and B10, twice it, none;
 * B11 a plain SUM.
 */
export function dowelBook(): Uint8Array {
  const s = new XSheet("Dowels");
  const parts: [string, number][] = [
    ["spindle", 120],
    ["cotter", 80],
    ["washer", 200],
    ["ferrule", 40],
  ];
  s.line(1, 1, [{ v: "part" }, { v: "count" }]);
  s.line(1, 4, [{ v: "over 100" }, { v: "how many" }]);
  parts.forEach(([part, count], i) => s.line(i + 2, 1, [{ v: part }, { v: count }]));
  const filter = { kind: "array", ref: "D2:E3", dynamic: true } as const;
  s.line(2, 4, [{ f: "_xlfn._xlws.FILTER(A2:B5,B2:B5>100)", v: "spindle", store: filter }, { v: 120, member: true }]);
  s.line(3, 4, [
    { v: "washer", member: true },
    { v: 200, member: true },
  ]);
  s.put(2, 7, { f: "_xlfn.SEQUENCE(4,1,41,41)", v: 41, store: { kind: "array", ref: "G2:G5", dynamic: true } });
  for (const r of [3, 4, 5]) s.put(r, 7, { v: 41 * (r - 1), member: true });
  s.line(7, 1, [{ v: "joined" }, { f: "_xlfn.CONCAT(_xlfn.UNIQUE(A2:A3))", v: "spindlecotter" }]);
  s.line(8, 1, [{ v: "absent" }, { f: '_xlfn.XLOOKUP("rivet",A2:A5,B2:B5)', v: { error: "#N/A" } }]);
  s.line(9, 1, [{ v: "sought" }, { f: '_xlfn.XLOOKUP("washer",A2:A5,B2:B5)' }]);
  s.line(10, 1, [{ v: "twice" }, { f: "B9*2" }]);
  s.line(11, 1, [{ v: "sum" }, { f: "SUM(B2:B5)", v: 440 }]);
  s.cols.push({ min: 1, max: 7, width: 16 });
  return writeXlsx({ title: "Dowels", sheets: [s], names: [], date1904: false });
}
