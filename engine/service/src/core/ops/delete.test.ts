// A delete of the last paragraph of a cell, a note or the body: Word keeps one paragraph in each, so the delete
// removes the text and the paragraph stays, empty but for a note's own mark, in both modes.
import type { DocState } from "@agentic-office/contracts";
import type { AnchorId, DocOp, OpId } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { verifyEffect } from "../guard/index.ts";
import { packagePart } from "../opc/index.ts";
import { acceptRevisions, rejectRevisions } from "../revisions/write/index.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { applyNumbered } from "./apply.ts";
import { apply, applied, context, mainXml, open, reopen, texts } from "./ops.fixture.ts";

const tc = (...paragraphs: string[]): string => `<w:tc>${paragraphs.join("")}</w:tc>`;
const base = open({
  body: [
    p(r("Intro."), '<w:r><w:footnoteReference w:id="1"/></w:r>'),
    `<w:tbl><w:tr>${tc(p(r("Cell one")))}${tc(p(r("Cell two")), p(r("Cell three")))}${tc("<w:p/>")}</w:tr></w:tbl>`,
    p(r("Last.")),
  ].join(""),
  footnotes: `<w:footnote w:id="1">${p("<w:r><w:footnoteRef/></w:r>", r(" The note text."))}</w:footnote>`,
});
type Scope = "body" | "fn";
const shown = (state: DocState, scope: Scope): string[] => texts(state, scope).map((b) => b.text);
const anchorIn = (scope: Scope, text: string): AnchorId => {
  const hit = texts(base, scope).find((b) => (text === "" ? b.text === "" : b.text.includes(text)));
  if (hit === undefined) throw new Error(`no block holds ${JSON.stringify(text)}`);
  return hit.anchor;
};
const xmlOf = (state: DocState): string =>
  mainXml(state) + (packagePart(state.doc, "/word/footnotes.xml")?.xml?.text ?? "");
const two = anchorIn("body", "Cell two");
const three = anchorIn("body", "Cell three");
const both: DocOp = {
  op: "delete_blocks",
  targets: [
    { anchor: two, expect: "Cell two" },
    { anchor: three, expect: "Cell three" },
  ],
};

describe("delete_blocks of a container's last paragraph", () => {
  test.each([
    { name: "a cell's only paragraph", scope: "body", text: "Cell one", left: "" },
    { name: "a cell's last paragraph", scope: "body", text: "Cell three", left: "" },
    { name: "the body's last paragraph", scope: "body", text: "Last.", left: "" },
    { name: "a note's only paragraph", scope: "fn", text: "The note text.", left: "⟦fn 1⟧" },
  ] as const)(
    "deleting a container's last paragraph empties it and keeps the paragraph: $name",
    ({ scope, text, left }) => {
      const anchor = anchorIn(scope, text);
      const was = shown(base, scope);
      const now = was.map((t) => (t.includes(text) ? left : t));
      const whole = was.find((t) => t.includes(text)) ?? "";
      const op: DocOp = { op: "delete_blocks", targets: [{ anchor, expect: whole }] };
      const tracked = applied(base, [op]);
      expect(shown(tracked.next, scope)).toEqual(now);
      expect(tracked.notes).toContainEqual({ note: "paragraph_emptied", anchor });
      expect(tracked.effect.deleted).toEqual([]);
      expect(tracked.effect.changed.map((c) => [c.anchor, c.after])).toEqual([[anchor, left]]);
      expect(verifyEffect(base, reopen(tracked.next), tracked.effect)).toEqual([]);
      expect(shown(acceptRevisions(tracked.next, tracked.effect.revisions), scope)).toEqual(now);
      expect(shown(rejectRevisions(tracked.next, tracked.effect.revisions), scope)).toEqual(was);
      const direct = applied(base, [op], "direct");
      expect(shown(reopen(direct.next), scope)).toEqual(now);
      expect(xmlOf(direct.next)).not.toMatch(/<w:(ins|del) /);
    },
  );

  test("a delete of several paragraphs deletes the others and empties the container's last", () => {
    const out = applied(base, [both], "direct");
    const now = shown(base, "body")
      .filter((t) => t !== "Cell two")
      .map((t) => (t === "Cell three" ? "" : t));
    expect(shown(out.next, "body")).toEqual(now);
    expect(texts(out.next).find((b) => b.anchor === three)?.text).toBe("");
    expect(out.effect.deleted.map((d) => d.anchor)).toEqual([two]);
    expect(verifyEffect(base, reopen(out.next), out.effect)).toEqual([]);
  });

  test("rejecting the revisions of one op that deleted a paragraph and emptied another restores both", () => {
    const id = 1 as OpId;
    const out = applyNumbered(base, [{ op: both, id }], context("tracked"));
    if (!out.outcome.ok) throw new Error(JSON.stringify(out.outcome.reason));
    const back = rejectRevisions(out.outcome.next, out.perOp.get(id) ?? []);
    expect(shown(back, "body")).toEqual(shown(base, "body"));
  });

  test("a paragraph the same call inserts after the last one lets that one be deleted", () => {
    const one = anchorIn("body", "Cell one");
    const out = applied(base, [
      { op: "delete_blocks", targets: [{ anchor: one, expect: "Cell one" }] },
      { op: "insert_blocks", where: "after", anchor: one, blocks: [{ text: "New cell" }] },
    ]);
    expect(out.effect.deleted.map((d) => d.anchor)).toEqual([one]);
    expect(out.notes.map((n) => n.note)).not.toContain("paragraph_emptied");
  });

  test("an empty last paragraph is refused with no_change, already empty", () => {
    const out = apply(base, [
      { op: "delete_blocks", targets: [{ anchor: anchorIn("body", ""), expect: "" }] },
    ]);
    expect(out.ok ? null : out.reason).toEqual({
      code: "no_change",
      index: 0,
      why: "already_empty",
    });
  });
});
