// A number made a text holds its first 15 digits, as Excel writes it, by & and by each function of texts; and TEXTJOIN
// told to pass over empty values passes over a formula that gives an empty text too.
import { afterEach, describe, expect, it } from "vitest";
import { removeCopies } from "./testing/files.ts";
import { typedFormulas } from "./testing/typed-formulas.ts";

afterEach(removeCopies);

const CELLS = [
  "A1: 4",
  "A2: =A1/3",
  "A3: =A1*1.1",
  "A4: wool",
  "A5: =IF(A1>9,1,\"\")",
  "A6: 0.0001",
  "A7: -2.5",
  "A8: =1/30000",
  "A9: =10^15",
  "A10: =99999.9999999999",
  "A11: 999999999999999",
];

const CASES: readonly (readonly [string, string | number])[] = [
  ['"x"&A2', "x1.33333333333333"],
  ['A3&" kg"', "4.4 kg"],
  ['"Total "&A1*1.1', "Total 4.4"],
  ['A2*100&"%"', "133.333333333333%"],
  ['"is "&-A2', "is -1.33333333333333"],
  ["A4&A1&A7&A6&A13&TRUE", "wool4-2.50.0001TRUE"],
  ["A10&A11", "99999.9999999999999999999999999"],
  ['CONCATENATE(A4,"-",A2)', "wool-1.33333333333333"],
  ['CONCAT(A2,"/",A3:A5)', "1.33333333333333/4.4wool"],
  ["CONCAT(A1,A1)*2", 88],
  ['TEXTJOIN(";",TRUE,A1:A7)', "4;1.33333333333333;4.4;wool;0.0001;-2.5"],
  ['TEXTJOIN(";",FALSE,A3:A5,A13,"b")', "4.4;wool;;;b"],
  ['TEXTJOIN(";",FALSE,A11:A14,A1)', "999999999999999;;;;4"],
  ['CONCAT(A12:A14,A1)', "4"],
  ['TEXTJOIN(", ",TRUE,A5,A4,A5)', "wool"],
  ['A9/3&""', "333333333333333"],
  ["LEN(A2)", 16],
  ["RIGHT(A2,2)", "33"],
  ["LEFT(A3,9)", "4.4"],
  ['SUBSTITUTE(A3,".",",")', "4,4"],
  ["UPPER(A2)", "1.33333333333333"],
  ["REPT(A3,2)", "4.44.4"],
  ['FIND(".",A3)', 2],
  ['IF(A3&""="4.4","same","other")', "same"],
  ['COUNTIF(A1:A3,">"&A1*1.1)', 0],
  ['COUNTIF(A1:A3,">="&A1*1.1)', 1],
];

describe("a number made a text", () => {
  it("holds its first 15 digits", async () => {
    const { values } = await typedFormulas(CELLS, CASES.map(([f]) => f));
    expect(CASES.map(([f], i) => [f, values[i]])).toEqual(CASES);
  });

  it("is 0 with no minus where a rounding or a minus leaves nothing", async () => {
    const cases: readonly (readonly [string, string | number])[] = [
      ['ROUND(-0.4,0)&"%"', "0%"],
      ['"by "&ROUND(A1-A3,0)', "by 0"],
      ['TRUNC(A7/10)&" kg"', "0 kg"],
      ['C1&" kg"', "0 kg"],
      ['-A13&""', "0"],
      ['-(A1>9)&A1', "04"],
      ["LEN(-A13)", 1],
      ['CONCAT(ROUND(A7/10,0),"/",A1)', "0/4"],
      ['ROUND(A7,0)&"%"', "-3%"],
    ];
    const { values } = await typedFormulas([...CELLS, "C1: =ROUND(A7/10,0)"], cases.map(([f]) => f));
    expect(cases.map(([f], i) => [f, values[i]])).toEqual(cases);
  });

  it("is left for Excel where Excel may write it as 3.3E-05 or 1E+15, and the receipt says what to write", async () => {
    const { values, receipt } = await typedFormulas(CELLS, ['"x"&A8', "A9&A4", 'COUNTIF(A1:A9,">"&A8)']);
    expect(values).toEqual([null, null, 6]);
    expect(receipt).toContain('write it by a code, as TEXT(A2,"#,##0") or TEXT(A2,"0.000000")');
  });
});
