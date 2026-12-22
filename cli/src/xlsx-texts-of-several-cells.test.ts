// Texts made of several cells and read as numbers inside SUMPRODUCT, as VALUE(MID(A2:A5,6,9)). Plain numbers are added
// up. Where one of them is a text ao reads itself, a thousands comma or a time, the cell holds no value and is named:
// one text's reading never stands for the whole list, whichever row the formula is in.
import { afterEach, describe, expect, it } from "vitest";
import { removeCopies } from "./testing/files.ts";
import { typedFormulas } from "./testing/typed-formulas.ts";

afterEach(removeCopies);

const column = (texts: readonly string[]): string[] => ["A1: Paid", ...texts.map((t, i) => `A${i + 2}: paid ${t}`)];
/** From E1 down, so that the rows of every text in A2 to A5 hold a formula, and rows of none. */
const FORMS = [
  "SUMPRODUCT(VALUE(MID(A2:A5,6,9)))",
  "SUMPRODUCT(--MID(A2:A5,6,9))",
  "SUMPRODUCT(MID(A2:A5,6,9)*1)",
  "SUMPRODUCT(VALUE(MID(A2:A5,6,9)))",
  'SUMPRODUCT(SUBSTITUTE(A2:A5,"paid ","")*1)',
  "SUMPRODUCT(IFERROR(MID(A2:A5,6,9)*1,0))",
  "MAX(INDEX(ROUND(MID(A2:A5,6,9),1),0))+SUMPRODUCT(VALUE(MID(A2:A5,6,9)))",
];

describe("texts of several cells read as numbers at once", () => {
  it("are added up where each is a plain number", async () => {
    const { values, receipt } = await typedFormulas(column(["1234.5", "12", "-7", "2E3"]), FORMS);
    expect(values).toEqual([3239.5, 3239.5, 3239.5, 3239.5, 3239.5, 3239.5, 5239.5]);
    expect(receipt).not.toContain("no stored value");
  });

  it("are looked at to the last, in a range that runs on past them too", async () => {
    const texts = Array.from({ length: 600 }, (_, i) => `${-100 - i}`);
    const forms = ["SUMPRODUCT(VALUE(MID(A2:A601,6,9)))", "SUMPRODUCT(IFERROR(VALUE(MID(A1:A9000,6,9)),0))"];
    expect((await typedFormulas(column(texts), forms)).values).toEqual([-239700, -239700]);
    expect((await typedFormulas(column([...texts.slice(1), "1,234"]), forms)).values).toEqual([null, null]);
  });

  it.each(["1,234.50", "09:15", "4 Mar 2026", "3/4", "5%", "$12", "(5)", "3-", " 7"])(
    "leave the cell for Excel, named, where one is %s, in whichever row",
    async (text) => {
      for (const texts of [[text, "12", "7", "2"], ["12", "7", "2", text]]) {
        const { values, receipt } = await typedFormulas(column(texts), FORMS);
        expect(values).toEqual(FORMS.map(() => null));
        expect(receipt).toContain("it reads texts it makes of several cells as numbers at once");
        expect(receipt).toContain("work the rows out in a column of their own");
      }
    },
  );
});
