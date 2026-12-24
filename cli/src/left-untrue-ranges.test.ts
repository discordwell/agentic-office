// A range typed as words, "rules 2 to 4": it names what stands between its ends too, so it holds where these stand in
// another order, and is no range any more where one of them went elsewhere.
import { afterEach, describe, expect, it } from "vitest";
import { removeCopies } from "./testing/files.ts";
import { left, para, type Edit } from "./testing/untrue.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const RULES = ["Ring the bell.", "Lock the gate.", "Dry the lamps.", "Sweep the shed.", "Feed the horses."];
const rule = (text: string): string => `<w:p><w:pPr><w:pStyle w:val="ListNumber"/></w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const rules = (says: string): string => wordFile("Yard rules.docx", [...RULES.map(rule), para(says)].join(""));
/** The rules in this order, each by what it was. */
const inOrder = (...order: readonly number[]): Edit => (lines) => {
  const at = RULES.map((r) => lines.findIndex((l) => l.includes(r)));
  return lines.map((l, k) => {
    const to = at.indexOf(k);
    return to < 0 ? l : (lines[at[(order[to] ?? 0) - 1] ?? k] ?? l);
  });
};

describe("a range typed as words", () => {
  it("is not named where what it holds stands in another order", async () => {
    expect(await left(rules("Rules 2 to 4 hold in winter."), inOrder(1, 3, 4, 2, 5))).toEqual([]);
    expect(await left(rules("Rules 2 to 4 hold in winter."), inOrder(1, 4, 3, 2, 5))).toEqual([]);
  });

  it("is named with the one apart that went elsewhere", async () => {
    expect(await left(rules("Rules 2 to 4 hold in winter."), inOrder(1, 3, 4, 5, 2))).toEqual([expect.stringContaining('Write "Rules 2 to 3, 5" there.')]);
    expect(await left(rules("Rules 1-3 hold in winter."), inOrder(4, 1, 2, 3, 5))).toEqual([expect.stringContaining('Write "Rules 2-4" there.')]);
  });
});
