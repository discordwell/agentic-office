// What a formula of days, of a list, of a choice or of an array comes to when a workbook is saved: what Excel shows for it, or
// nothing (null) where that cannot be had here, so that Excel works it out.
import { expect, test } from "vitest";
import { folderSaved, type FolderSaved, type Plain } from "../testing/folder.ts";
import { made, rows, type Rows } from "../testing/sheets.ts";
import { worked, workedCases, type Case } from "../testing/worked.ts";

const right = async (lines: readonly string[], cases: readonly Case[]): Promise<void> => expect(await workedCases(lines, cases)).toEqual(cases);
/** Rows of a sheet as the lines of its cells, from row 1, none for an empty one. */
const cellLines = (all: readonly (readonly Plain[])[]): string[] => all.flatMap((row, r) => row.flatMap((v, c) => (v === null ? [] : [`${String.fromCharCode(65 + c)}${r + 1}: ${v}`])));

test("days before March 1900, an empty cell's among them, days off and parts of a year count as in Excel", async () => {
  const cells = ["A1: 2026-05-04", "A2: 2026-05-06", "A3: 2026-05-07", "A4: 60", "A6: 61", "A7: due", "C1: 2012-01-01", "C2: 2012-07-30", "C3: 2031-03-31", "C4: 2031-09-15", "C5: 2034-09-15", "D1: 3", "D2: 5", "D4: 9", "E1: 2", "E2: 1", "E3: 8", "E4: 6"];
  await right(cells, [
    ["YEAR(A9)", 1900], ["MONTH(A9)", 1], ["DAY(A9)", 0], ["WEEKDAY(A9)", 7], ["MONTH(A4)*100+DAY(A4)", 229], ["MONTH(A6)*100+DAY(A6)", 301], ["MONTH(A7)", "#VALUE!"],
    ["WORKDAY(A1,3,A2:A3)", 46153], ["WORKDAY(A1,-1,A2:A3)", 46143], ["WORKDAY.INTL(A1,1,1,A2:A3)", 46147], ["EDATE(A1,1)", 46177], ["DATE(YEAR(A9),MONTH(A9)+1,0)", 31], ["DATE(YEAR(A4),3,0)", 60], ["DATE(YEAR(A4),3,1)", 61],
    ["EDATE(A9,1)", null], ['DATEDIF(A9,A1,"y")', null], ['IF(A9="","",EOMONTH(A9,0))', ""], ['IFERROR(EDATE(A9,1),"none")', null],
    ["COVARIANCE.P(D1:D2,E1:E2)", -0.5], ["COVARIANCE.S(D1:D4,E1:E4)", null], ["SUMX2PY2(D1:D4,E1:E4)", null],
    // Whichever day is written first; the 31st as the 30th; over more than a year by the mean length of its years.
    ["ROUND(YEARFRAC(C1,C2),8)", 0.58055556], ["ROUND(YEARFRAC(C2,C1,1),8)", 0.57650273], ["ROUND(YEARFRAC(C2,C1,3),8)", 0.57808219], ["YEARFRAC(C4,C3)*360", 165], ["YEARFRAC(C3,C4,4)*360", 165],
    ["ROUND(YEARFRAC(C5,C3,1)*365.25,6)", 1264], ["ROUND(YEARFRAC(C3,C5,2)*360,6)", 1264], ["YEARFRAC(C2,A9,1)", null], ["YEARFRAC(C2,C1,7)", "#NUM!"], ["DAYS360(C2,C1)", -209],
  ]);
});

const STEPS = cellLines([
  ["grams", "fee", "kind", null, null, null, "grams", "fee"], [0, 1.1, "card", null, null, null, null, null, null, null, null, null, null, null, 500], [100, 1.9, "letter", null, null, null, 100, 1.9, null, null, null, null, null, null, 0],
  [500, 3.4, "parcel", null, null, null, null, null, null, null, null, null, null, null, 2000], [2000, 6.8, "tube", null, null, null, 500, 3.4, null, null, null, null, null, null, 100], [null, null, null, null, null, null, 500, 3.6], [], [], [null, null, null, null, null, null, "from January"],
  ...rows(10, 19, () => []), [null, null, null, null, null, null, null, null, null, 0, 100, null, 500], [null, null, null, null, null, null, null, null, null, 1.1, 1.9, null, 3.4],
]);

test("a lookup of the nearest value passes over empty rows, headings and notes, and is left for Excel over a list out of order", async () => {
  await right(STEPS, [
    ["VLOOKUP(350,A:B,2,TRUE)", 1.9], ["VLOOKUP(350,$A$2:$B$90,2)", 1.9], ["LOOKUP(620,A2:A90,B2:B90)", 3.4], ["LOOKUP(620,A2:B90)", 3.4], ["INDEX(B2:B90,MATCH(620,A2:A90))", 3.4], ["MATCH(9000,A:A,1)", 5], ["MATCH(-1,A2:A90,1)", "#N/A"], ["LOOKUP(9.99E+307,B:B)", 6.8],
    ['LOOKUP("zzzz",C:C)', "tube"], ['LOOKUP("mail",C2:C90,B2:B90)', 1.9], ['VLOOKUP("n/a",A2:B90,2,TRUE)', "#N/A"], ["HLOOKUP(700,J20:Z21,2,TRUE)", 3.4], ["VLOOKUP(350,G2:H40,2,TRUE)", 1.9], ["VLOOKUP(500,G:H,2,TRUE)", 3.6],
    ["VLOOKUP(Z1,A:B,2,TRUE)", 1.1], ["VLOOKUP(0,G2:H40,2,FALSE)", "#N/A"], ["LOOKUP(9.99E+307,O:O)", 100], ["MATCH(-5,O2:O5,1)", "#N/A"], ["MATCH(300,O2:O5,1)", null], ['IF(Z1="","none",MATCH(300,O2:O5,1))', "none"], ["MATCH(300,O2:O5,0)", "#N/A"], ["AE19+1", null],
    ["VLOOKUP(500,A2:B5,2,FALSE())", 3.4], ['LOOKUP(2,{1,2,3},{"a","b","c"})', "b"], ['XLOOKUP(700,G2:G30,H2:H30,"none",1)', "none"], ["XLOOKUP(300,G2:G30,H2:H30,,-1)", 1.9],
  ]);
});

const BALES = cellLines([["kind", "weight", "plot"], ["flax", 10, "north"], ["hemp", 20, "east"], ["jute", 30, "south"], ["hemp", 40, "west"], ["ramie", 50, "hill"], ["Jute", 5, "shore"]]);

test("a lookup in a list that the formula makes gives the last row that holds its conditions, or by columns put side by side, or none", async () => {
  await right(BALES, [
    ['LOOKUP(2,1/(A2:A7="jute"),B2:B7)', 5], ['LOOKUP(2,1/((A2:A7="hemp")*(B2:B7>=20)),B2:B7)', 40], ['LOOKUP(2,1/((A2:A7="flax")+(A2:A7="ramie")),A2:A7)&"!"', "ramie!"], ["LOOKUP(9.99E+307,1/(B2:B7<=B4),A2:A7)", "Jute"], ['LOOKUP(2,1/(A2:A7="coir"),B2:B7)', "#N/A"],
    ['LOOKUP(2,1/EXACT(A2:A7,"jute"),B2:B7)', null],
    ['VLOOKUP("hill",CHOOSE({1,2},C2:C7,A2:A7),2,FALSE)', "ramie"], ['VLOOKUP("south",CHOOSE({2,1},$A:$A,$C:$C),2,0)', "jute"], ['VLOOKUP("south",IF({1,0},C2:C7,B2:B7),2,FALSE)', 30], ["HLOOKUP(20,CHOOSE({1;2},A3:C3,A4:C4),2,FALSE)", 30],
    ["SUM(CHOOSE({1,2},B2:B7,B2:B7))", null], ['MATCH("hemp",CHOOSE({1},A2:A7),0)', null], ['VLOOKUP("hill",CHOOSE({1,2},C2:C7,A2:A7),COLUMN(B1),FALSE)', null],
  ]);
});

test("XLOOKUP and XMATCH of one value come to it, first or last, by a wildcard, the next smaller, along a row, or what is given for none", async () => {
  await right([...BALES, "E2: hemp", "E4: 0"], [
    ['XLOOKUP("hemp",A1:A7,B1:B7,,0,-1)', 40], ['XLOOKUP("hemp",A2:A7,B2:B7)', 20], ['XLOOKUP(E2,A:A,C:C)&"!"', "east!"], ['XLOOKUP("coir",A2:A7,B2:B7,"none")', "none"], ['XLOOKUP("coir",A2:A7,B2:B7)', "#N/A"], ['XLOOKUP("r*",A2:A7,B2:B7,,2)', 50], ["XLOOKUP(45,B2:B7,A2:A7,,-1)", "hemp"],
    ['XLOOKUP("weight",A1:C1,A3:C3)', 20], ['XLOOKUP(2,{1,2,3},{"low","mid","high"})', "mid"], ['XMATCH("hemp",A2:A7,0,-1)*10+XMATCH("jute",A2:A7)', 43], ['XLOOKUP(E3,A2:A7,B2:B7,"none")', "none"], ["XLOOKUP(E4,B2:B9,A2:A9)", "#N/A"], ["XLOOKUP(E3,B2:B9,A2:A9)", null], ['XLOOKUP(1,(A2:A7="hemp")*(B2:B7>20),C2:C7)', "west"],
  ]);
});

test("COUNTIF, SUMIF and their kin take empty cells and numbers for no word, words by their order, and numbers as Excel reads them", async () => {
  const jobs = [...cellLines([["state", "hours", "share", "<>closed"], ["open", 1, 0.5, "closed"], ["closed", 2, 0.25, "<=on hold"], [null, 4, 0.75, '="<>"&D2'], [7, 8, 1], ["Closed", 16, 0.1, ">=50%"], ["on hold", 32, 0.5, '="<="&A7'], ["open", 64, 0.2]]), "G2: 46081", "G3: 46082", "G4: 46100", "H2: x", 'H3: =IF(H2="y",1,"")', "H5: 3"];
  await right(jobs, [
    ['COUNTIF(A2:A10,"<>closed")', 7], ['SUMIF(A2:A8,"<>closed",B2:B8)', 109], ['COUNTIFS(A2:A8,"<>closed",B2:B8,">5")', 3], ['AVERAGEIFS(B2:B8,A2:A8,"<>closed")', 21.8], ['MINIFS(B4:B8,A4:A8,"<>closed")', 4], ['MAXIFS(B3:B6,A3:A6,"<>closed")', 8], ['SUMIFS(B2:B8,A2:A8,"<>"&D2,A2:A8,"<>"&D5)', 105],
    ["SUMIF(A2:A8,D1,B2:B8)", 109], ["SUMIF(A2:A8,D4,B2:B8)", 109], ["SUMIF(A2:A8,D3,B2:B8)", 50], ["SUMIF(A2:A8,D7,B2:B8)", 50], ["SUMIF(C2:C8,D6,B2:B8)", 45], ["SUMIF(A2:A8,D2,B2:B8)", 18],
    ['SUMIF(A2:A8,">=on hold",B2:B8)', 97], ['SUMIF(B2:B8,">="&B6)', 112], ['COUNTIFS(A2:A8,">=d",A2:A8,"<p")', 3], ['COUNTIF(B2:B8,">$20")', 2], ['COUNTIF(C2:C8,">=9:00")', 4], ['COUNTIF(G2:G4,">=March 1, 2026")', 2],
    ['COUNTIF(H2:H5,"=")', 1], ['COUNTIF(H2:H5,"")', 2], ['SUMIF(A2:A8,"open",B2)', 65], ['SUMIF(A2:A3,"open",B2:B8)', 1], ['AVERAGEIF(A2:A8,"closed",B2)', 9], ['SUMIFS(B2:B8,A2:A7,"open")', "#VALUE!"], ['COUNTIFS(A2:A8,"open",B2:B7,">1")', "#VALUE!"],
  ]);
});

test("a list in braces is worked out item by item inside a function that takes a list", async () => {
  await right(BALES, [
    ['OR(ISNUMBER(SEARCH({"zz","la"},A2)))', true], ['COUNT(FIND({"f","x","z"},A2))', 2], ["SUM(LARGE(B2:B7,{1,2,3}))", 120], ["AVERAGE(SMALL(B2:B7,{1,2}))", 7.5], ['SUM(COUNTIFS(A2:A7,{"hemp","flax"},B2:B7,">10"))', 2], ['SUM(COUNTIFS(A2:A7,{"hemp","jute"},B2:B7,{">20";"<20"}))', 3],
    ['SUM(SUMIFS(B2:B7,A2:A7,{"hemp","ramie"}))', 110], ['SUMPRODUCT((A2:A7={"flax","ramie"})*B2:B7)', 60], ['SUM(VLOOKUP({"jute","ramie"},A2:C7,2,FALSE))', 80], ['SUM(COUNTIFS(A2:A7,INDEX({"flax","hemp"},2)))', 2], ['TEXTJOIN("+",TRUE,COUNTIF(A2:A7,{"hemp","flax"}))', "2+1"], ["NPV(0.25,{5,25})", 20],
    ["SUM(LINEST({1,2,4},{2,3,9}))", null],
  ]);
});

test("a sum or a difference that comes to nothing is 0, also to the formulas that read it, and an operation around it keeps the crumb", async () => {
  await right(["A1: 0.5", "A2: 0.4", "A3: 0.1", "A4: 1.1"], [
    ["0.5-0.4-0.1", 0], ["A1-A2-A3", 0], ["A3+0.2-0.3", 0], ["SUM(A1,-A2)-A3", 0], ["(A4-1)+-0.1", 0], ["TIME(17,45,0)-TIME(9,0,0)-TIME(8,45,0)", 0], ['IF(AE2<0,"short","even")', "even"], ["AE2*1E+17", 0],
    ["1*(0.5-0.4-0.1)", -(2 ** -55)], ["(0.5-0.4-0.1)", -(2 ** -55)], ["999999999999999-999999999999998", 1], ["A3-0.099999", 0.1 - 0.099999],
  ]);
});

test("a function of a number that has no answer is an error to those around it", async () => {
  await right(["A1: 1.0000001", "A2: 1000", "A3: 200"], [
    ["IFERROR(ACOS(A1),0)*6371", 0], ["IFERROR(ASIN(-A1),-90)", -90], ['IF(ISERROR(EXP(A2)),"too large","fits")', "too large"], ['IF(EXP(A2)>1,"more","less")', "#NUM!"], ['IFERROR(FACT(A3),"too large")', "too large"], ["IFERROR(1/(1+EXP(A2)),-1)", -1], ["EXP(0)+FACT(5)+ACOS(1)", 121], ["-EXP(0)^2", 1], ['ACOS("x")', "#VALUE!"],
  ]);
});

test("where a formula takes a branch that can be worked out it has its value, whatever stands in the others, and none where it takes the one that cannot", async () => {
  const cells = ["A2: 3", "A3: 0", "B2: 2027-04-09", "C2: 0.0", "D2: =1/0", "F1: 2.5", "F2: 4", "F3: 6.5", "G1: 1.75", "G2: 3", "G3: 5.25"], LONG = 'TEXT(B2,"[$-409]mmmm d, yyyy")', FORMAT = 'CELL("format",B2)';
  await right(cells, [
    [`IF(A2>0,"reeled",${LONG})`, "reeled"], [`IF(A2>0,"reeled",${FORMAT})`, "reeled"], ['IF(A2>0,"reeled",WEBSERVICE("https://example.com"))', "reeled"], ['IF(A2>0,"reeled",TEXT(A2,C2))', "reeled"], [`IF(A3>0,${LONG},A2*2)`, 6], [`IFERROR(A2/2,${LONG})`, 1.5], [`IFNA(A2*2,${FORMAT})`, 6],
    [`IFS(A2>9,${LONG},A2>0,"reeled")&CHOOSE(1,"-",${FORMAT})&SWITCH(A2,1,${LONG},3,"slack",${FORMAT})`, "reeled-slack"], [`UPPER(TRIM(IF(A2>0," reeled ",${LONG})))`, "REELED"], [`IFERROR(IF(A2>0,D2,${LONG}),"cut")`, "cut"],
    [`IF(A3>0,"reeled",${LONG})`, null], [`IFERROR(D2,${FORMAT})`, null], [`IFERROR(IF(A3>0,"reeled",${LONG}),"")`, null], [`IF(ISERROR(IF(A3>0,"reeled",${FORMAT})),"cut","whole")`, null], ['SUM(2,IF(A3>0,1,CELL("row",B2)))', null], [`IF(A2>0,"reeled","slack")&${FORMAT}`, null], ["AE11&1", null],
    // A range that IF hands whole to a function; CHOOSE does so here, and an IF of single cells is one value.
    ["SUM(IF(A2>0,F1:F3,G1:G3))", null], ["INDEX(IF(A2>0,F1:F3,G1:G3),2)", null], ["INDEX(CHOOSE(IF(A2>0,1,2),F1:F3,G1:G3),2)", 4], ["SUM(IF(A2>0,F1,G1))", 2.5],
  ]);
});

test("a branch that a later save takes gets its value then, and one it leaves loses it, with what reads them", async () => {
  const file = made({ S: [["Coil"]] });
  const first = await folderSaved(file, { "sheets/S.md": (l) => [...l, "A2: 3", "A3: 0", "B2: 2027-04-09", ...[2, 3].flatMap((r) => [`E${r}: =IF(A${r}>0,"reeled",TEXT(B2,"[$-409]mmmm d, yyyy"))`, `F${r}: =E${r}&"!"`]), "E4: =EDATE(B9,1)", "F4: =E4+1", "G4: =F4+C1", "C1: 1"] });
  const results = (r: FolderSaved): Plain[] => ["E2", "F2", "E3", "F3", "F4", "G4"].map(r.result);
  const second = await folderSaved(first.file, { "sheets/S.md": (l) => l.map((x) => x.replace(/^2 \|(.*)\| 3 /u, "2 |$1| 0 ").replace(/^A2: 3$/u, "A2: 0").replace(/^A3: 0$/u, "A3: 5").replace(/^C1: 1$/u, "C1: 2")) });
  expect([results(first), results(second)]).toEqual([["reeled", "reeled!", null, null, null, null], [null, null, "reeled", "reeled!", null, null]]);
});

const LOGS: Rows = [["Wood", "State", "Weight", "Length", "Felled"], ["Maple", "dry", 4, 2.5, 45658], ["Beech", "wet", 7, 1, 45689], ["Spruce", "dry", 2, 3, 45660], ["Maple", "wet", 9, 2, 45720], ["Birch", "wet", null, 8, 45662], ["Beech", "dry", 5, 1.5, 45694], ["Spruce", "wet", 3, 4, 45723], ["Maple", "dry", "n/a", 2, 45665]];

test("an array formula the workbook holds is worked out anew over every cell of its ranges, and one over several cells fills each", async () => {
  // The value of each once D4 is 9.5 in place of 3 and B7 wet in place of dry; null for one left to Excel.
  const cases: readonly (readonly [string, Plain])[] = [
    ['SUM(IF(A2:A9="Maple",IF(B2:B9="dry",D2:D9)))', 4.5], ['SUM(IF(B2:B9="wet",D2:D9))', 16.5], ['AVERAGE(IF(B2:B9="wet",D2:D9))', 3.3], ['MIN(IF(B2:B9="wet",C2:C9))', 0], ['MAX(IF(LEFT(A2:A9,1)="S",D2:D9))', 9.5], ['MEDIAN(IF(B2:B9="dry",D2:D9))', 2.5], ["SUM(IF(MONTH(E2:E9)=1,D2:D9))", 22],
    ["SUM(IFERROR(C2:C9*D2:D9,0))", 73.5], ["MAX(ABS(D2:D9-3))", 6.5], ['INDEX(D2:D9,MATCH(1,(B2:B9="dry")*(D2:D9>2.5),0))', 9.5], ['IFERROR(INDEX(A2:A9,SMALL(IF(B2:B9="wet",ROW(A2:A9)-ROW(A2)+1),4)),"none")', "Beech"], ['_xlfn.TEXTJOIN(", ",TRUE,IF(B2:B9="wet",A2:A9,""))', "Beech, Maple, Birch, Beech, Spruce"],
    ['MAXA(IF(B2:B9="wet",D2:D9))', null], ['SUM(COUNTIF(A2:A9,A2:A3))', 5],
  ];
  for (const dynamic of [false, true]) {
    const file = made({ Logs: LOGS }, (s) => {
      cases.forEach(([f], k) => s.put(k + 2, 7, { f, store: { kind: "array", ref: `G${k + 2}`, dynamic } }));
      const over = (col: number, ref: string, f: string, n: number): void => rows(0, n - 1, (k) => k).forEach((k) => s.put(k + 2, col, k === 0 ? { f, store: { kind: "array", ref, dynamic: false } } : { member: true }));
      over(9, "I2:I4", "D2:D4*2", 3);
      over(10, "J2:J3", 'SUM(IF(B2:B9="dry",D2:D9))', 2);
      over(11, "K2:K3", "D2:D4*2", 2);
    });
    const r = await folderSaved(file, { "sheets/Logs.md": (l) => l.map((x) => x.replace("4 | Spruce | dry | 2 | 3 ", "4 | Spruce | dry | 2 | 9.5 ").replace("7 | Beech | dry ", "7 | Beech | wet ")) });
    expect(cases.map(([f], k) => [f, r.result(`G${k + 2}`)])).toEqual(cases);
    expect(["I2", "I3", "I4", "J2", "J3", "K2", "K3"].map(r.result)).toEqual([5, 2, 19, 14, 14, null, null]);
  }
});

test("a formula that Excel works out over a whole range only as an array formula goes in as one of its cell, any other as a plain one", async () => {
  const skiffs = ["Wherry moored 4 2.5", "Punt adrift 1 1", "Coble moored 6 3", "Wherry adrift 2 #N/A", "Dory adrift 2 8", "Punt moored 3 1.5"].map((l) => l.split(" "));
  const file = made({ S: [["Skiff", "State", "Oars", "Tar"], ...skiffs.map(([a = "", b = "", c, d]) => [a, b, Number(c), d === "#N/A" ? { v: { error: "#N/A" as const } } : Number(d)])] });
  const cases: readonly (readonly [string, Plain, "array" | "plain"])[] = [
    ["SUM(C2:C7*C2:C7)", 70, "array"], ['MAX(IF(B2:B7="moored",C2:C7))', 6, "array"], ['INDEX(C2:C7,MATCH(1,(A2:A7="Punt")*(B2:B7="moored"),0))', 3, "array"], ['TEXTJOIN(", ",TRUE,IF(B2:B7="adrift",A2:A7,""))', "Punt, Wherry, Dory", "array"], ["SUM(LEN(A2:A7))", 29, "array"], ["SUMPRODUCT(IFERROR(D2:D7,0))", 16, "array"],
    ['SUM(IFERROR(VALUE(SUBSTITUTE(B2:B7,"moored","1,5")),0))', null, "array"], ["COUNTA(UNIQUE(A2:A7))", 4, "array"], ['SUM(FILTER(C2:C7,B2:B7="moored"))', 13, "array"], ['XLOOKUP(1,(A2:A7="Punt")*(B2:B7="moored"),C2:C7)', 3, "array"], ['SUM(LARGE(C2:C7,ROW(INDIRECT("1:"&C7))))', 13, "array"],
    ['SUMPRODUCT((B2:B7="moored")*C2:C7)', 13, "plain"], ['MATCH(1,INDEX((A2:A7="Punt")*(B2:B7="moored"),0),0)', 6, "plain"], ['AGGREGATE(15,6,C2:C7/(B2:B7="moored"),2)', 4, "plain"], ["SUM(C2:C7,D2:D4)", 24.5, "plain"],
  ];
  const r = await folderSaved(file, { "sheets/S.md": (l) => [...l, ...cases.map(([f], k) => `G${k + 2}: =${f}`), "H2: {=SUM(C2:C7*D2:D2)}", "H3: {=SUM(C2:C7)}", "I2:I4: =SUM(IF($A$2:$A$7=A2,$C$2:$C$7))"] });
  const kept = (row: number, col: number): string | undefined => r.model.sheets[0]?.cells.get(row, col)?.formula?.storage;
  expect(cases.map(([f], k) => [f, r.result(`G${k + 2}`), kept(k + 2, 7)])).toEqual(cases);
  expect([r.result("H2"), kept(2, 8), r.result("H3"), kept(3, 8), ["I2", "I3", "I4"].map(r.result), kept(4, 9)]).toEqual([45, "array", 18, "plain", [6, 4, 6], "array"]);
});
