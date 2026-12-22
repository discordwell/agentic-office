import { describe, expect, it } from "vitest";
import { plainSaid, withoutMarks } from "./plain.ts";
import type { WordBlock } from "./types.ts";

const text = (words: string, marks: readonly ("b" | "i" | "sup")[] = []) => ({ t: "text" as const, text: words, marks });
const REFUSAL =
  'Not saved.\n- styles.md line 4: once saved, this line would read "The **rope** is short", not as you wrote it (the marks of "rope"), which is the save\'s fault.';

const BLOCKS: readonly WordBlock[] = [
  { k: "heading", page: 1, level: 1, text: [text("The "), text("rope", ["b"]), text(" is short")] },
  { k: "paragraph", page: 1, text: [text("The barrow is "), text("new", ["i"])] },
  { k: "paragraph", page: 2, text: [text("Old "), text("rope", ["b", "i"])] },
];

describe("withoutMarks", () => {
  it("sets each line that holds the word named plain, its words kept, and leaves the others", () => {
    const got = withoutMarks(BLOCKS, REFUSAL);
    expect(got?.blocks[0]).toEqual({ ...BLOCKS[0], text: [text("The rope is short")] });
    expect(got?.blocks[1]).toEqual(BLOCKS[1]);
    expect(got?.blocks[2]).toEqual({ ...BLOCKS[2], text: [text("Old rope")] });
    expect(got?.lines).toEqual([
      { page: 1, text: "The rope is short" },
      { page: 2, text: "Old rope" },
    ]);
  });

  it("is null where no marked line holds the word, or the refusal is of something else", () => {
    expect(withoutMarks(BLOCKS, REFUSAL.replaceAll("ope", "iver"))).toBeNull();
    expect(withoutMarks(BLOCKS, "- body.md line 3: the change is too large")).toBeNull();
    const [first] = withoutMarks(BLOCKS, REFUSAL)?.blocks ?? [];
    expect(withoutMarks(first === undefined ? [] : [first], REFUSAL)).toBeNull();
  });
});

describe("plainSaid", () => {
  it("names each line set plain, with its page, and says nothing of none", () => {
    expect(plainSaid([])).toEqual([]);
    expect(plainSaid([{ page: 3, text: "The rope is short" }])).toEqual([expect.stringContaining('"The rope is short" on page 3')]);
  });
});
