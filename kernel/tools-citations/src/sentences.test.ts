import { describe, expect, test } from "vitest";
import { splitSentences } from "./index.ts";

function sentences(text: string): string[] {
  return splitSentences(text).map((s) => text.slice(s.start, s.end));
}

describe("splitSentences", () => {
  test("terminal punctuation followed by space and a capital ends a sentence", () => {
    expect(sentences("One is here. Two is there! Three? Four.")).toEqual([
      "One is here.",
      "Two is there!",
      "Three?",
      "Four.",
    ]);
  });

  test("closing quotes and brackets stay with the sentence they close", () => {
    expect(sentences('He said "stop." Then left. (See above.) Next.')).toEqual([
      'He said "stop."',
      "Then left.",
      "(See above.)",
      "Next.",
    ]);
  });

  test("a lower-case word after the period continues the sentence", () => {
    expect(sentences("Use the form, e.g. the long one. Done.")).toEqual([
      "Use the form, e.g. the long one.",
      "Done.",
    ]);
  });

  test("decimals, versions, and section numbers end nothing", () => {
    expect(sentences("Rate is 4.5 percent under § 64-310.4(b). Next.")).toEqual([
      "Rate is 4.5 percent under § 64-310.4(b).",
      "Next.",
    ]);
  });

  test("the abbreviations of legal citation end nothing", () => {
    expect(sentences("See Admin. Code § 2-531 and 42 U.S.C. § 1320d-2. Next.")).toEqual([
      "See Admin. Code § 2-531 and 42 U.S.C. § 1320d-2.",
      "Next.",
    ]);
    expect(sentences("Smith v. Jones held it. Pub. L. No. 117-58 changed it. Done.")).toEqual([
      "Smith v. Jones held it.",
      "Pub. L. No. 117-58 changed it.",
      "Done.",
    ]);
    expect(sentences("Filed Nov. 17, 2026 in Dist. Ct. Today.")).toEqual([
      "Filed Nov. 17, 2026 in Dist. Ct. Today.",
    ]);
  });

  test("titles and initials end nothing", () => {
    expect(sentences("Dr. Lee and J. Ortiz met. They agreed.")).toEqual([
      "Dr. Lee and J. Ortiz met.",
      "They agreed.",
    ]);
  });

  test("a labeled letter at a sentence end does end it", () => {
    expect(sentences("This is Class A. Reporting follows.")).toEqual([
      "This is Class A.",
      "Reporting follows.",
    ]);
  });

  test("an abbreviation that can end a sentence ends one before a common sentence start", () => {
    expect(sentences("Pens, paper, etc. The rest waits. Acme Inc. Holdings bought it.")).toEqual([
      "Pens, paper, etc.",
      "The rest waits.",
      "Acme Inc. Holdings bought it.",
    ]);
  });

  test("a word that is also a numbering abbreviation ends a sentence before a capital", () => {
    expect(sentences("The answer is no. The rule holds. See No. 5 for more.")).toEqual([
      "The answer is no.",
      "The rule holds.",
      "See No. 5 for more.",
    ]);
  });

  test("an ellipsis before a capital ends a sentence, and before lower case does not", () => {
    expect(sentences("It went on… and on. Then… Silence.")).toEqual([
      "It went on… and on.",
      "Then…",
      "Silence.",
    ]);
  });

  test("a sentence runs across the lines of one paragraph", () => {
    expect(sentences("The rule\napplies here. Next\nline.")).toEqual([
      "The rule\napplies here.",
      "Next\nline.",
    ]);
  });

  test("a block start also starts a sentence", () => {
    expect(
      sentences("# Findings\n\nNo period here\n- one item\n- two item\n\n> quoted text"),
    ).toEqual(["Findings", "No period here", "one item", "two item", "quoted text"]);
  });

  test("an ordered list item is a block, and a year after a period is not a list", () => {
    expect(sentences("1. First step.\n2. Second step.")).toEqual(["First step.", "Second step."]);
    expect(sentences("It began in\n2024. Then it grew.")).toEqual([
      "It began in\n2024.",
      "Then it grew.",
    ]);
  });

  test("ranges are half-open UTF-16 offsets, with no whitespace at either edge", () => {
    const text = "  \u{1F4DC} Scroll here.  \r\nNext one.  ";
    const ranges = splitSentences(text);
    expect(ranges.map((r) => text.slice(r.start, r.end))).toEqual([
      "\u{1F4DC} Scroll here.",
      "Next one.",
    ]);
    expect(ranges[0]?.start).toBe(2);
  });

  test("a text with no prose has no sentences", () => {
    expect(splitSentences("")).toEqual([]);
    expect(splitSentences("\n\n   \n---\n")).toEqual([]);
  });

  test("a period inside a marker's pin quote ends no sentence", () => {
    expect(sentences('It applies.[^S7 "within 4 hours. Then report."] Next.')).toEqual([
      'It applies.[^S7 "within 4 hours. Then report."]',
      "Next.",
    ]);
  });
});
