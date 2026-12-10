// A decided change that holds one end of a range: accepting a deletion, or rejecting an insertion, that took the
// change's element whole with a bookmark's start in it would leave the bookmark's end, and the file's own package
// check would refuse the save at the turn's close. The marker stays where the change was.
import type { DocState } from "@agentic-office/contracts";
import type { DocOp } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { revisionsOf } from "../revisions/registry/index.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { apply, mainXml, open, texts } from "./ops.fixture.ts";

const TALIA = 'w:author="Talia Ferro" w:date="2026-11-02T10:31:00Z"';
const START = '<w:bookmarkStart w:id="4" w:name="_Ref_fee"/>';
const END = '<w:bookmarkEnd w:id="4"/>';

/** A paragraph whose tracked change, a deletion or an insertion, holds a bookmark's start; its end is after the change. */
const holding = (change: "del" | "ins"): DocState => {
  const run = change === "del" ? "<w:r><w:delText>old </w:delText></w:r>" : r("new ");
  return open({
    body: p(
      r("Fees "),
      `<w:${change} w:id="7" ${TALIA}>${START}${run}</w:${change}>`,
      r("rise"),
      END,
      r(" now."),
    ),
  });
};

const decide = (s: DocState, choice: "accept" | "reject"): DocState => {
  const keys = revisionsOf(s.doc).entries.map((e) => e.key);
  const op: DocOp = { op: "review_revisions", choice, select: { by: "keys", keys } };
  const out = apply(s, [op], "direct");
  if (!out.ok) throw new Error(`refused: ${JSON.stringify(out.reason)}`);
  return out.next;
};

const markers = (s: DocState): { readonly starts: number; readonly ends: number } => ({
  starts: mainXml(s).split('<w:bookmarkStart w:id="4"').length - 1,
  ends: mainXml(s).split('<w:bookmarkEnd w:id="4"').length - 1,
});

describe("a decided change that holds one end of a bookmark", () => {
  test("accepted as a deletion, leaves the bookmark both its markers", () => {
    const next = decide(holding("del"), "accept");
    expect(texts(next).map((b) => b.text)).toEqual(["Fees rise now."]);
    expect(markers(next)).toEqual({ starts: 1, ends: 1 });
  });

  test("rejected as an insertion, leaves the bookmark both its markers", () => {
    const next = decide(holding("ins"), "reject");
    expect(texts(next).map((b) => b.text)).toEqual(["Fees rise now."]);
    expect(markers(next)).toEqual({ starts: 1, ends: 1 });
  });
});
