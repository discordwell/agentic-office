import { expect, test } from "vitest";
import { withoutMarks } from "./plain.ts";
import type { WordBlock } from "./types.ts";

const text = (words: string, marks: readonly ("b" | "i")[] = []) => ({ t: "text" as const, text: words, marks });

test("where a word's look cannot be stored, the lines with that word are set plain with their words kept, and the others stay", () => {
  const refusal = 'Not saved.\n- styles.md line 4: once saved, this line would read "The **rope** is short", not as you wrote it (the marks of "rope"), which is the save\'s fault.';
  const blocks: readonly WordBlock[] = [
    { k: "heading", page: 1, level: 1, text: [text("The "), text("rope", ["b"]), text(" is short")] },
    { k: "paragraph", page: 1, text: [text("The barrow is "), text("new", ["i"])] },
    { k: "paragraph", page: 2, text: [text("Old "), text("rope", ["b", "i"])] },
  ];
  expect(withoutMarks(blocks, refusal)).toEqual({
    blocks: [{ ...blocks[0], text: [text("The rope is short")] }, blocks[1], { ...blocks[2], text: [text("Old rope")] }],
    lines: [{ page: 1, text: "The rope is short" }, { page: 2, text: "Old rope" }],
  });
  expect(withoutMarks(blocks, "- body.md line 3: the change is too large")).toBeNull();
});
