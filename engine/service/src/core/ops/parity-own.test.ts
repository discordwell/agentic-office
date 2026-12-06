// The turn's own insertion cut by a later call of the turn is dropped, not struck through: Word
// removes your own inserted words when you delete them. Another turn's insertion, the agent's included, is struck.
import type { DocState } from "@agentic-office/contracts";
import type { AnchorId, DocOp } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { newRevisions } from "../revisions/registry/index.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { anchorOf, applied, context, mainXml, open, texts } from "./ops.fixture.ts";
import { applyOps } from "./apply.ts";

const base = open({ body: p(r("The fee is due.")) + p(r("The end.")) });
const fee = anchorOf(base, "The fee");
const edit = (anchor: AnchorId, expect: string, replace: string): DocOp => ({
  op: "replace_text",
  anchor,
  expect,
  replace,
});
/** The w:del elements' deleted text, in document order. */
const struck = (s: DocState): string[] =>
  [...mainXml(s).matchAll(/<w:delText[^>]*>([^<]*)<\/w:delText>/gu)].map((m) => m[1] ?? "");

describe("the turn's own words, cut", () => {
  test("in the middle of its insertion, go with no deletion mark", () => {
    const first = applied(base, [edit(fee, "fee is", "fee is very much")]).next;
    const second = applied(first, [edit(fee, "very much", "much")], "tracked").next;
    expect(texts(second)[0]?.text).toBe("The fee is much due.");
    expect(struck(second)).toEqual([]);
    expect(mainXml(second)).not.toContain("very");
  });

  test("with the document's own words, go while the document's are struck", () => {
    const first = applied(base, [edit(fee, "fee is", "fee surely is")]).next;
    const second = applied(first, [edit(fee, "surely is", "was")]).next;
    expect(texts(second)[0]?.text).toBe("The fee was due.");
    expect(struck(second)).toEqual(["is"]);
    expect(mainXml(second)).not.toContain("surely");
  });

  test("as a whole paragraph the turn inserted, go with it, and a later turn's cut is struck", () => {
    const added = applied(base, [
      { op: "insert_blocks", where: "after", anchor: fee, blocks: [{ text: "A new line." }] },
    ]).next;
    const line = anchorOf(added, "A new line");
    const gone = applied(added, [
      { op: "delete_blocks", targets: [{ anchor: line, expect: "A new" }] },
    ]).next;
    expect(texts(gone).map((b) => b.text)).toEqual(["The fee is due.", "The end."]);
    expect(newRevisions(base.doc, gone.doc)).toEqual([]);
    const later = {
      ...context("tracked", 20),
      stamp: { author: "ao agent (Dana Okafor)", date: "2026-11-21T09:00:00Z" },
    };
    const out = applyOps(added, { base: 0 as never, ops: [edit(line, "new line", "line")] }, later);
    if (!out.ok) throw new Error(JSON.stringify(out.reason));
    expect(struck(out.next)).toEqual(["new "]);
  });
});
