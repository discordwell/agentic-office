// set_list's `numbers`: a new numbered list numbered the way its first number was typed, as Word's automatic numbered
// lists take "a) " or "(i) " typed at a paragraph's start: the format, the signs around the number, and the number.
import type { DocState } from "@agentic-office/contracts";
import type { DocOp } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { p, r } from "../wml/docx.fixture.ts";
import { anchorOf, applied, apply, open, reopen, texts } from "./ops.fixture.ts";

const base = (): DocState =>
  open({
    body: ["Steps:", "Open the hall.", "Close the hall.", "Lock up."].map((t) => p(r(t))).join(""),
  });
const label = (s: DocState, words: string): string | null =>
  texts(s).find((b) => b.text.includes(words))?.list?.label ?? null;

/** The first two steps as a new list numbered as `numbers`, the second joined to the first. */
function listed(numbers: string): DocState {
  const b = base();
  const first = reopen(
    applied(b, [{ op: "set_list", anchor: anchorOf(b, "Open"), kind: "number", numbers }]).next,
  );
  return reopen(
    applied(first, [
      { op: "set_list", anchor: anchorOf(first, "Close"), like: anchorOf(first, "Open") },
    ]).next,
  );
}

describe("set_list's numbers", () => {
  test.each([
    ["a)", ["a)", "b)"]],
    ["(i)", ["(i)", "(ii)"]],
    ["A.", ["A.", "B."]],
    ["1)", ["1)", "2)"]],
    ["(iv)", ["(iv)", "(v)"]],
    ["c.", ["c.", "d."]],
  ])("%s numbers the new list's items %j", (numbers, labels) => {
    const s = listed(numbers);
    expect([label(s, "Open"), label(s, "Close")]).toEqual(labels);
  });

  test.each([
    ["no number", { kind: "number", numbers: "x9" }],
    ["a bulleted list", { kind: "bullet", numbers: "a)" }],
    ["no kind", { numbers: "a)" }],
  ])("is refused with %s", (_, fields) => {
    const b = base();
    const op = { op: "set_list" as const, anchor: anchorOf(b, "Open"), ...fields } as DocOp;
    const out = apply(b, [op]);
    expect(out.ok ? "applied" : out.reason.code).toBe("invalid_input");
  });
});
