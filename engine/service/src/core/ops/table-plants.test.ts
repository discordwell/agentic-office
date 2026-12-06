// Planted table writers: each declares one op's effect and writes something else, judged as checks.test.ts judges a
// plant. A writer that also inserts a row in another table, checked with what the op's receipts
// declare, fails scope; one that puts the new row in the next table, read through the declared anchors, trips the
// effect guard. Through applyOps the bind check refuses both first, as a core_fault.
import type { DocState } from "@agentic-office/contracts";
import type { AnchorId, DocOp } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { byAnchor, checkDraft, differences, shownStories, tableBlocks } from "../checks/index.ts";
import { verifyEffect } from "../guard/index.ts";
import { DEFAULT_LIMITS } from "../opc/index.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { applied, open, reopen, STAMP } from "./ops.fixture.ts";
import { rowsOf, tbl, tc, tr } from "./tables.fixture.ts";

const base = (): DocState =>
  open({
    body: [
      p(r("Intro.")),
      tbl([tr([tc("A1"), tc("A2")]), tr([tc("B1"), tc("B2")])], [2000, 2000]),
      p(r("Between.")),
      tbl([tr([tc("C1"), tc("C2")])], [2000, 2000]),
      p(r("End.")),
    ].join(""),
  });

/** A row after row `k` of the document's rows, in whichever table holds it. */
const rowAfter = (s: DocState, k: number): DocOp => ({
  op: "insert_blocks",
  where: "after",
  anchor: rowsOf(s)[k]?.anchor ?? ("" as AnchorId),
  blocks: [{ cells: ["New 1", "New 2"] }],
});

describe("planted table writers", () => {
  test("a writer that also inserts a row in another table fails scope.unreceipted_change", () => {
    const s = base();
    const clean = applied(s, [rowAfter(s, 0)]);
    const faulty = applied(s, [rowAfter(s, 0), rowAfter(s, 2)]).next;
    // What the op's receipts declare, as the session declares a write (session/write.ts).
    const declared = new Map(
      differences(byAnchor(shownStories(s) ?? []), byAnchor(shownStories(clean.next) ?? [])).map(
        (d) => [d.anchor, d.after?.text ?? null] as const,
      ),
    );
    const reshaped = new Set((clean.effect.reshaped ?? []).map((x) => x.anchor));
    for (const b of tableBlocks(clean.next, reshaped, STAMP)) declared.set(b.anchor, b.text);
    const ctx = {
      mode: "tracked" as const,
      stamp: STAMP,
      limits: DEFAULT_LIMITS,
      declared: [...declared].map(([anchor, text]) => ({ anchor, text })),
      parts: clean.effect.parts,
      decisions: [],
      comments: [],
    };
    const unreceipted = (draft: DocState): string[] =>
      checkDraft(s, draft, [], ctx).flatMap((c) =>
        c.statements.flatMap((x) =>
          x.kind === "scope.unreceipted_change" ? [x.anchor as string] : [],
        ),
      );
    expect(unreceipted(clean.next)).toEqual([]);
    // Rows: table 1's first, the declared new one, its second; table 2's first, the undeclared new one.
    const extra = rowsOf(faulty)[4]?.anchor;
    expect(extra === undefined || declared.has(extra)).toBe(false);
    expect(unreceipted(faulty)).toContain(extra);
  });

  test.each(["tracked", "direct"] as const)(
    "a writer that puts the new row in the next table trips the effect guard, %s",
    (mode) => {
      const s = base();
      const declared = applied(s, [rowAfter(s, 0)], mode);
      const faulty: DocState = {
        doc: applied(s, [rowAfter(s, 2)], mode).next.doc,
        anchors: declared.next.anchors,
      };
      expect(verifyEffect(s, reopen(declared.next), declared.effect)).toEqual([]);
      const diffs = verifyEffect(s, reopen(faulty), declared.effect);
      expect(diffs.map((d) => d.what)).toContain("block_unexpected");
    },
  );
});
