// The full scope check: a draft whose receipt names one block of a part, and which also changes only the run
// formatting of another block of that part, is stated on that block. Its text is the same, so a check that compares
// text alone passes it. A note added before others moves their ids, which is no change to them; their words are.
import type { CheckContext, DocState } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import {
  anchorIn,
  applyIn,
  openStories,
  partText,
  storiesDocx,
} from "../comments/stories.fixture.ts";
import { DEFAULT_LIMITS, mainDocumentPart, replaceParts } from "../opc/index.ts";
import { anchorOf, applied, mainXml, open, STAMP } from "../ops/ops.fixture.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { checkScope } from "./scope.ts";

const BODY = [
  p(r("Fee is $4.95 a month.")),
  p(r("Payments are due on the first business day.")),
  p(r("Last line.")),
].join("");

const base = open({ body: BODY });
const fee = anchorOf(base, "Fee is");
const due = anchorOf(base, "Payments are due");
const edited = applied(base, [
  { op: "replace_text", anchor: fee, expect: "$4.95", replace: "$5.25" },
]).next;

function ctx(declared: CheckContext["declared"]): CheckContext {
  return {
    mode: "tracked",
    stamp: STAMP,
    limits: DEFAULT_LIMITS,
    declared,
    parts: [mainDocumentPart(base.doc)],
    decisions: [],
    comments: [],
  };
}

/** The draft with one run's properties changed in its main part, and its anchors as they were. */
function bolded(state: DocState, text: string): DocState {
  const xml = mainXml(state).replace(
    `<w:r><w:t xml:space="preserve">${text}`,
    `<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">${text}`,
  );
  const out = replaceParts(state.doc, [{ part: mainDocumentPart(state.doc), text: xml }]);
  if (!out.ok) throw new Error(out.refusal.detail);
  return { doc: out.doc, anchors: state.anchors };
}

describe("the full scope check", () => {
  test("a run formatted outside the receipts is stated on its block", () => {
    const planted = bolded(edited, "Payments are due");
    expect(mainXml(planted)).not.toBe(mainXml(edited));
    const out = checkScope(base, planted, ctx([{ anchor: fee, text: "Fee is $5.25 a month." }]));
    expect(out.statements).toEqual([{ kind: "scope.unreceipted_change", anchor: due }]);
  });

  test("a note added before others moves their ids, which changes no note, and a note's words changed besides are stated", () => {
    const notes = openStories(storiesDocx());
    const out = applyIn(notes, [
      {
        op: "insert_note",
        anchor: anchorIn(notes, "body", "The memo opens"),
        expect: "The memo",
        kind: "fn",
        blocks: [{ text: "A new first note." }],
      },
    ]);
    if (!out.ok) throw new Error(JSON.stringify(out.reason));
    const refs = [...mainXml(out.next).matchAll(/<w:footnoteReference w:id="(\d+)"\/>/gu)];
    expect(refs.map((m) => m[1])).toEqual(["1", "2", "3"]);
    const named = {
      ...ctx(
        [...out.effect.changed, ...out.effect.formatted, ...out.effect.inserted].map((e) => ({
          anchor: e.anchor,
          text: "",
        })),
      ),
      parts: out.effect.parts,
    };
    expect(checkScope(notes, out.next, named).statements).toEqual([]);
    const part = "/word/footnotes.xml" as PartName;
    const changed = replaceParts(out.next.doc, [
      {
        part,
        text: (partText(out.next, part) ?? "").replace("See rule 14-220.", "See rule 14-221."),
      },
    ]);
    if (!changed.ok) throw new Error(changed.refusal.detail);
    const planted = { doc: changed.doc, anchors: out.next.anchors };
    expect(checkScope(notes, planted, named).statements).toEqual([
      { kind: "scope.unreceipted_change", anchor: anchorIn(notes, "fn", "See rule") },
    ]);
  });

  test("the same change named by a receipt is not stated, and a clean draft states nothing", () => {
    const planted = bolded(edited, "Payments are due");
    const named = [
      { anchor: fee, text: "Fee is $5.25 a month." },
      { anchor: due, text: "Payments are due on the first business day." },
    ];
    expect(checkScope(base, planted, ctx(named)).state).toBe("pass");
    expect(checkScope(base, edited, ctx(named.slice(0, 1))).state).toBe("pass");
  });
});
