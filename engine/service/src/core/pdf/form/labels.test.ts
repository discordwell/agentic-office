import { describe, expect, test } from "vitest";
import type { FieldLabel } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { matchLabel, shapeLabel } from "./label-text.ts";

const label = (text: string): FieldLabel => ({
  text,
  source: "left",
  sure: true,
  alsoTooltip: null,
  hint: null,
});
const FIELDS = [
  {
    anchor: "a" as AnchorId,
    label: label("5. Daytime phone"),
    section: "Part 1. Applicant",
    tooltip: null,
  },
  {
    anchor: "b" as AnchorId,
    label: label("7a. Wages"),
    section: "Part 2. Monthly household income",
    tooltip: null,
  },
  {
    anchor: "c" as AnchorId,
    label: label("7c. Total (add lines 7a and 7b)"),
    section: "Part 2. Monthly household income",
    tooltip: null,
  },
  {
    anchor: "d" as AnchorId,
    label: label("Line 3"),
    section: null,
    tooltip: "Spouse’s first name",
  },
];

describe("the label matcher", () => {
  test("every word of the query among a label's words, or its section's and label's together", () => {
    expect(matchLabel("Daytime phone", FIELDS)).toEqual(["a"]);
    expect(matchLabel("Part 2 · Wages", FIELDS)).toEqual(["b"]);
    expect(matchLabel("7A", FIELDS)).toEqual(["b", "c"]);
  });

  test("a tooltip hits only when no label does, under look-alike folding", () => {
    expect(matchLabel("spouse's first name", FIELDS)).toEqual(["d"]);
    expect(matchLabel("line 3", FIELDS)).toEqual(["d"]);
    expect(matchLabel("", FIELDS)).toEqual([]);
  });
});

describe("a label as a person reads it", () => {
  test("a line number repeated at the end goes; a long label keeps its first sentence or clause", () => {
    expect(shapeLabel("6 Total taxes before adjustments  6")).toBe(
      "6 Total taxes before adjustments",
    );
    expect(
      shapeLabel(
        "1 Name of entity/individual. An entry is required. (For a sole proprietor or disregarded entity, enter the owner's name on line 1.)",
      ),
    ).toBe("1 Name of entity/individual.");
    expect(
      shapeLabel(
        "b Account Transcript, which contains information on the financial status of the account, such as payments made on the account",
      ),
    ).toBe("b Account Transcript");
    expect(
      shapeLabel("Title (if line 1a above is a corporation, partnership, estate, or trust)"),
    ).toBe("Title (if line 1a above is a corporation, partnership, estate, or trust)");
  });

  test("a line keeps the sentence that names its result, and a condition gives way to what is entered", () => {
    expect(
      shapeLabel("9 Add lines 1z, 2b, 3b, 4b, 5b, 6b, 7a, and 8. This is your total income 9"),
    ).toBe("9 Add lines 1z, 2b, 3b, 4b, 5b, 6b, 7a, and 8. This is your total income");
    expect(
      shapeLabel(
        "(i) If you (and/or your spouse) have one or more jobs, then enter the total taxable annual pay from all jobs, plus any income entered on Form W-4",
      ),
    ).toBe("(i) enter the total taxable annual pay from all jobs");
  });
});
