import { describe, expect, test } from "vitest";
import { parseMarkers, splitSentences } from "./index.ts";

function handles(text: string): string[] {
  return parseMarkers(text).flatMap((m) => m.handles);
}

describe("a marker inside code is text", () => {
  test("inline code", () => {
    expect(handles("Write `[^S7]` to cite. Real.[^S8]")).toEqual(["S8"]);
  });

  test("inline code with a longer backtick run that holds single backticks", () => {
    expect(handles("See ``a ` [^S7] ` b`` here.[^S8]")).toEqual(["S8"]);
  });

  test("inline code that spans two lines of one paragraph", () => {
    expect(handles("Start `code\n[^S7] more` end.[^S8]")).toEqual(["S8"]);
  });

  test("an unclosed backtick run is literal, so the marker after it counts", () => {
    expect(handles("A lone ` backtick.[^S7]")).toEqual(["S7"]);
  });

  test("an escaped backtick opens no code span", () => {
    expect(handles("Not code \\`[^S7]` here.")).toEqual(["S7"]);
  });

  test("fenced code with backticks and with tildes", () => {
    expect(
      handles("Before.[^S1]\n\n```ts\nconst x = '[^S7]';\n```\n\n~~~\n[^S8]\n~~~\nAfter.[^S2]"),
    ).toEqual(["S1", "S2"]);
  });

  test("a fence closes only on a run at least as long as its opener", () => {
    expect(handles("````\n```\n[^S7]\n````\nAfter.[^S2]")).toEqual(["S2"]);
  });

  test("an unclosed fence runs to the end", () => {
    expect(handles("Before.[^S1]\n```\n[^S7]\n\nstill code [^S8]")).toEqual(["S1"]);
  });

  test("indented code after a blank line", () => {
    expect(handles("Para.[^S1]\n\n    code [^S7]\n\nPara.[^S2]")).toEqual(["S1", "S2"]);
  });

  test("an indented line that continues a paragraph is prose, not code", () => {
    expect(handles("Para starts\n    and continues.[^S7]")).toEqual(["S7"]);
  });

  test("code inside a list item and inside a block quote", () => {
    const text = "- Item.[^S1]\n  ```\n  [^S7]\n  ```\n> Quote.[^S2]\n> ```\n> [^S8]\n> ```";
    expect(handles(text)).toEqual(["S1", "S2"]);
  });

  test("code blocks hold no sentence", () => {
    const text = "One.\n\n```\nTwo. Three.\n```\n\n    Four. Five.\n\nSix.";
    expect(splitSentences(text).map((s) => text.slice(s.start, s.end))).toEqual(["One.", "Six."]);
  });

  test("a period inside inline code ends no sentence", () => {
    const text = "Call `a.b(). Then` once. Next.";
    expect(splitSentences(text).map((s) => text.slice(s.start, s.end))).toEqual([
      "Call `a.b(). Then` once.",
      "Next.",
    ]);
  });
});
