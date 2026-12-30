// Headers, footers and notes as edit targets. Under the default policy a header or footer is protected_part. A note keeps
// its number first and its body inside it.
import { expect, it } from "vitest";
import type { DocOp } from "@agentic-office/types";
import { anchorIn, applyIn, DEFAULT_POLICY, openStories, storiesDocx } from "./stories.fixture.ts";

const base = openStories(storiesDocx());

it("an edit of a header or a footer is refused as protected under the default policy", () => {
  for (const [scope, part, starts, expected] of [["hdr1", "header", "Clinic", "memo"], ["ftr1", "footer", "Page", "footer"]] as const)
    for (const op of [
      { op: "replace_text", anchor: anchorIn(base, scope, starts), expect: expected, replace: "notice" },
      { op: "insert_blocks", where: "after", anchor: anchorIn(base, scope, ""), blocks: [{ text: "x" }] },
    ] satisfies DocOp[]) {
      const r = applyIn(base, [op], "tracked", DEFAULT_POLICY);
      expect(r.ok ? null : r.reason).toMatchObject({ code: "protected_part", part });
    }
});

it("an edit of a note that drops its number, or puts text before it, is refused", () => {
  const first = anchorIn(base, "fn", "See rule");
  const refused = (op: DocOp) => {
    const r = applyIn(base, [op]);
    return r.ok ? null : r.reason;
  };
  expect(refused({ op: "replace_text", anchor: first, expect: "⟦fn 1⟧ See", replace: "See" })).toMatchObject({ code: "would_drop_atom", how: "missing" });
  expect(refused({ op: "replace_text", anchor: first, expect: "⟦fn 1⟧", replace: "Note ⟦fn 1⟧" })).toMatchObject({ code: "would_drop_atom", how: "reordered" });
  expect(refused({ op: "insert_blocks", where: "before", anchor: anchorIn(base, "fn", "First part"), blocks: [{ text: "x" }] })?.code).toBe("invalid_input");
});
