import type { InlineToken, Mark } from "@agentic-office/contracts";
import { describe, expect, it } from "vitest";
import { blockContent } from "./lines.ts";
import { textBlock } from "./testing/index.ts";

const run = (text: string, ...marks: Mark[]): InlineToken => ({ t: "text", text, marks });
const line = (inline: readonly InlineToken[]): string =>
  blockContent(textBlock("k3f9am", inline), {
    styleMarks: new Map(),
    defaults: new Map([["", "Normal"]]),
    byAnchor: new Map(),
  });

const LINES: readonly (readonly [string, readonly InlineToken[], string])[] = [
  [
    "words whose marks cross print as tags",
    [run("one", "b"), run("two", "b", "i"), run("three", "i")],
    "<b>one<i>two</i></b><i>three</i>",
  ],
  ["a bold word prints in **", [run("fee", "b")], "**fee**"],
  ["an italic word prints in *", [run("fee", "i")], "*fee*"],
  ["a struck word prints in ~~", [run("fee", "s")], "~~fee~~"],
  ["an underlined word prints in <u>", [run("fee", "u")], "<u>fee</u>"],
  [
    "superscript and subscript print in their tags",
    [run("x"), run("2", "sup"), run(" H"), run("2", "sub"), run("O")],
    "x<sup>2</sup> H<sub>2</sub>O",
  ],
  [
    "an underlined blank keeps its underline",
    [run("Signature: "), run("          ", "u")],
    "Signature: <u>          </u>",
  ],
  [
    "a bold space at a span's edge prints outside **",
    [run("rises to "), run("$7.25 ", "b"), run("a month")],
    "rises to **$7.25** a month",
  ],
  [
    "a link bold in every word prints inside **",
    [
      {
        t: "link",
        target: "https://marlow.example/appeals",
        children: [run("appeals page", "b")],
      },
    ],
    "**[appeals page](https://marlow.example/appeals)**",
  ],
];

describe("marks in a line", () => {
  it.each(LINES)("golden line: %s", (_name, inline, want) => {
    expect(line(inline)).toBe(want);
  });
});
