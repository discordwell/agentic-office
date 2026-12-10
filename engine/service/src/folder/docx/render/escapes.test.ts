// The escape rule on every change: a drawn line reads back as written, with no needless backslash.
import type { InlineToken } from "@agentic-office/contracts";
import * as fc from "fast-check";
import { describe, expect, it } from "vitest";
import { readContent } from "../parse/line.ts";
import { NBSP } from "@agentic-office/contracts/marks";
import { blockContent } from "./lines.ts";
import { drawnBlock } from "./testing/arbitrary.ts";
import { textBlock } from "./testing/index.ts";
import { blockProblems } from "./testing/properties.ts";

const CTX = { styleMarks: new Map(), defaults: new Map([["", "Normal"]]), byAnchor: new Map() };
const plain = (text: string): string =>
  blockContent(textBlock("k3f9am", [{ t: "text", text, marks: [] }]), CTX);

describe("the escape rule", () => {
  it("a line with markup characters reads back as written, each backslash needed", () => {
    fc.assert(
      fc.property(drawnBlock, (c) => {
        expect(blockProblems(c)).toEqual([]);
      }),
      { numRuns: 150, seed: 2311 },
    );
  });

  it("a link whose words start ^1 escapes its ^, so it reads back as a link and not an open note", () => {
    const link: InlineToken = {
      t: "link",
      target: "https://tolvey.example/appeals",
      children: [{ t: "text", text: "^1aa", marks: [] }],
    };
    const drawn = { block: textBlock("k3f9am", [link]), styleMarks: [] };
    expect([blockContent(drawn.block, CTX), blockProblems(drawn)]).toEqual([
      "[\\^1aa](https://tolvey.example/appeals)",
      [],
    ]);
  });

  it("an unpaired marker stays as typed; a paired one, or a sign at a line's start, takes one backslash", () => {
    expect(plain("rates * 1.1")).toBe("rates * 1.1");
    expect(plain("a *b* c").match(/\\/gu)).toHaveLength(1);
    expect(plain("# not a heading")).toBe("\\# not a heading");
    expect(plain("- not an item")).toBe("\\- not an item");
    expect(plain("[draft] notice")).toBe("\\[draft] notice");
    expect(plain(`costs 8${NBSP}a.m.`)).toBe("costs 8⍽a.m.");
    expect(readContent(plain("a *b* c"), true).content).toMatchObject({
      text: [{ t: "text", text: "a *b* c", marks: [] }],
    });
  });
});
