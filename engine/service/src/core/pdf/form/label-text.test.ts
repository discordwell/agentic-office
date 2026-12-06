// A long label whose aside opens and never closes, as on USCIS's I-485, must not make the label finder's patterns
// backtrack without end. On such patterns the first test does not return for minutes.
import { describe, expect, test } from "vitest";
import { shapeLabel } from "./label-text.ts";

describe("shapeLabel", () => {
  test("a long label loses an aside that never closes", () => {
    const words = (n: number, w: string): string => Array.from({ length: n }, () => w).join(" ");
    expect(shapeLabel(`1. ${words(30, "Provide")} (${words(80, "see")}`)).toBe(
      `1. ${words(30, "Provide")}`,
    );
  });

  test("still drops a closed aside of six words or more", () => {
    const text =
      "12. Name of the employer who filed the petition for you (if any, as it appears on the approval notice) and its address in full";
    expect(shapeLabel(text)).not.toContain("approval notice");
  });
});
