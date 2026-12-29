import { expect, test } from "vitest";
import { tokenizeFormula, type TokenKind } from "./index.ts";

const READABLE = [
  'IF(C5=0,"",(D5-C5)/C5)', "SUM($A$1:B$10)", "'O''Brien'!A1", "'[1]My Sheet'!$A$1", "[1]Rates!B2*[2]!Growth", "'C:\\Docs\\[Rates.xlsx]Rates'!B2", "SUM('Jan 26:Dec 26'!B2:B9)",
  "Sheet1!#REF!+#REF!", "Table1[[#This Row],[Q1]:[Q4]]", "Table1[[#Headers],[Rate '#1]]", "[@Amount]*Table1[#Totals]", "SUM(A:A)+SUM($3:$5)+COUNTA(Data!B:B)", '{1,-2.5;"a",TRUE}',
  "1.5E+3+.5+3.", "A1:B2 B2:C3", "_xlfn._xlws.SORT(A2:A9)+_xlfn.SINGLE(B1:B9)", "_xlfn.LET(_xlpm.x,1,_xlpm.x+1)", "LOG10(A1)+ATAN2(B1,C1)", "A1#+@B1:B9", "_xlnm.Print_Area",
  "Données!A1+名前", "IFERROR(A1/B1,#N/A)&#DIV/0!", "A1\n+\r\nB1\t*2", "XFE1+A0+A01+XFD1048576", "TRUE+FALSE()+true", '[1]!LUCANET("Ist")', "Sheet・1!$A$1:$A$9",
];

test("a formula that Excel writes is read to its last letter, each piece from where the one before it ends", () => {
  const pieces = (f: string): string => {
    const t = tokenizeFormula(f);
    if (!t.ok) return t.why;
    let at = 0;
    for (const x of t.tokens.list) at = x.start === at ? x.end : Number.NaN;
    return f.slice(0, at);
  };
  expect(READABLE.map(pieces)).toEqual(READABLE);
});

test("a text that is no formula is refused with why", () => {
  const cases = [
    ["", "an empty formula"], ['"unclosed', "an unclosed string"], ["SUM(A1", "an unclosed ( or {"], ["A1)", "a ) with no ("], ["A1;B1", "a ; outside an array"], ["{1,{2}}", "a { inside an array"],
    ["A1~B1", 'the character "~"'], ["$+1", "a $ that starts no reference"], ["#WHAT!", "an unknown error literal"], ["Table1[Amount", "an unclosed structured reference"], ["0:5", "a malformed number"],
  ];
  expect(cases.map(([f = ""]) => [f, tokenizeFormula(f)])).toEqual(cases.map(([f, why]) => [f, expect.objectContaining({ ok: false, why })]));
});

test("each piece of a formula is one token of its kind", () => {
  const kinds = (formula: string): TokenKind[] => {
    const t = tokenizeFormula(formula);
    return t.ok ? t.tokens.list.map((x) => x.kind) : [];
  };
  expect(kinds('IF(A1>0,"y",{1;2})')).toEqual(["func", "open", "ref", "op", "number", "comma", "string", "comma", "brace_open", "number", "semicolon", "number", "brace_close", "close"]);
  const call = ["func", "open", "ref", "comma", "number", "close"];
  expect(kinds("INDEX(A:A,1):INDEX(A:A,2)")).toEqual([...call, "op", ...call]);
  expect([kinds("Data!A1:B2"), kinds("LOG10(2)"), kinds("A1 B1")]).toEqual([["ref"], ["func", "open", "number", "close"], ["ref", "space", "ref"]]);
});
