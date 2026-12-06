import { describe, expect, it } from "vitest";
import { printTokens, tokenizeFormula, type TokenKind } from "./index.ts";

const READABLE = [
  "D5-C5",
  'IF(C5=0,"",(D5-C5)/C5)',
  "SUM($A$1:B$10)",
  "'FY 27 Lines'!D6:F9",
  "'O''Brien'!A1",
  "'[1]My Sheet'!$A$1",
  "[1]Rates!B2*[2]!Growth",
  "'C:\\Docs\\[Rates.xlsx]Rates'!B2",
  "SUM(Jan:Dec!B2)",
  "SUM('Jan 26:Dec 26'!B2:B9)",
  "Sheet1!#REF!+#REF!",
  "Table1[[#This Row],[Q1]:[Q4]]",
  "Table1[[#Headers],[Rate '#1]]",
  "[@Amount]*Table1[#Totals]",
  "SUM(A:A)+SUM($3:$5)+COUNTA(Data!B:B)",
  '{1,-2.5;"a",TRUE}',
  "1.5E+3+.5+3.",
  "A1:B2 B2:C3",
  "SUM((A1,B1))",
  "_xlfn._xlws.SORT(A2:A9)+_xlfn.SINGLE(B1:B9)",
  "_xlfn.LET(_xlpm.x,1,_xlpm.x+1)",
  "LOG10(A1)+ATAN2(B1,C1)",
  "A1#+@B1:B9",
  "_xlnm.Print_Area",
  "Données!A1+名前",
  "IFERROR(A1/B1,#N/A)&#DIV/0!",
  "A1\n+\r\nB1\t*2",
  "XFD1048576",
  "XFE1+A0+A01",
  "TRUE+FALSE()+true",
  '[1]!LUCANET("Ist")',
  "Sheet・1!$A$1:$A$9",
];

describe("the tokenizer reads every formula Excel writes and prints it back byte for byte", () => {
  it.for(READABLE)("%s", (formula) => {
    const t = tokenizeFormula(formula);
    expect(t.ok ? printTokens(t.tokens) : t.why).toBe(formula);
  });
});

describe("a reference in lower case", () => {
  it("reads as the same cells and prints from its fields in Excel's upper case", () => {
    const t = tokenizeFormula("a1+$b$2");
    expect(t.ok && printTokens(t.tokens)).toBe("A1+$B$2");
  });
});

describe("a formula the tokenizer cannot read is refused with where and why", () => {
  it.for([
    ["", "an empty formula"],
    ['"unclosed', "an unclosed string"],
    ["SUM(A1", "an unclosed ( or {"],
    ["A1)", "a ) with no ("],
    ["A1;B1", "a ; outside an array"],
    ["{1,{2}}", "a { inside an array"],
    ["A1~B1", 'the character "~"'],
    ["$+1", "a $ that starts no reference"],
    ["#WHAT!", "an unknown error literal"],
    ["Table1[Amount", "an unclosed structured reference"],
    ["0:5", "a malformed number"],
  ] as const)("%s: %s", ([formula, why]) => {
    const t = tokenizeFormula(formula);
    expect(t.ok ? "read" : t.why).toBe(why);
  });
});

describe("each piece of a formula is one token of its kind", () => {
  const kinds = (formula: string): TokenKind[] => {
    const t = tokenizeFormula(formula);
    return t.ok ? t.tokens.list.map((x) => x.kind) : [];
  };
  it("a function, its parentheses and its arguments", () => {
    expect(kinds('IF(A1>0,"y",{1;2})')).toEqual([
      "func",
      "open",
      "ref",
      "op",
      "number",
      "comma",
      "string",
      "comma",
      "brace_open",
      "number",
      "semicolon",
      "number",
      "brace_close",
      "close",
    ]);
  });
  it("a sheet-qualified area is one reference, and a range of two calls is an operator", () => {
    expect(kinds("Data!A1:B2")).toEqual(["ref"]);
    const call = ["func", "open", "ref", "comma", "number", "close"];
    expect(kinds("INDEX(A:A,1):INDEX(A:A,2)")).toEqual(call.concat(["op"], call));
  });
  it("a cell name followed by ( is a function", () => {
    expect(kinds("LOG10(2)")).toEqual(["func", "open", "number", "close"]);
  });
  it("spaces are their own tokens, so the intersection operator is kept", () => {
    expect(kinds("A1 B1")).toEqual(["ref", "space", "ref"]);
  });
});
