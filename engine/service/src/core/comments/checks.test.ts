// The hard checks on comment writes: every marker closes, every comment is declared, and a writer that also changes a
// word fails.
import { describe, expect, it } from "vitest";
import type {
  CheckContext,
  CheckStatement,
  DeclaredComment,
  DocState,
} from "@agentic-office/contracts";
import type { DocOp, PartName } from "@agentic-office/types";
import { checkDraft } from "../checks/index.ts";
import { checkPackage } from "../checks/package.ts";
import { DEFAULT_LIMITS, replaceParts, savePackage } from "../opc/index.ts";
import {
  anchorIn,
  applyIn,
  openStories,
  partText,
  reopened,
  STAMP,
  storiesDocx,
} from "./stories.fixture.ts";

const base = openStories(storiesDocx({ thread: true }));
const thread = anchorIn(base, "body", "Clinics shall report");
const last = anchorIn(base, "body", "The last paragraph");
const OPS: DocOp[] = [
  { op: "add_comment", anchor: last, expect: "last paragraph", text: "Shorten this." },
  { op: "add_comment", anchor: thread, expect: "within 24", text: "Is 24 right?" },
];

function write(
  state: DocState,
  ops: readonly DocOp[],
): { next: DocState; parts: PartName[]; ids: string[] } {
  const r = applyIn(state, ops);
  if (!r.ok) throw new Error(JSON.stringify(r.reason));
  return {
    next: reopened(r.next),
    parts: [...r.effect.parts],
    ids: r.effect.comments.map((c) => c.id),
  };
}

function declared(ops: readonly DocOp[]): DeclaredComment[] {
  return ops.flatMap((op): DeclaredComment[] =>
    op.op === "add_comment"
      ? [{ action: "add", on: op.anchor, text: op.text }]
      : op.op === "reply_comment"
        ? [{ action: "reply", on: op.anchor, text: op.text }]
        : op.op === "resolve_comment"
          ? [{ action: "resolve", on: op.anchor, text: "" }]
          : [],
  );
}

function ctx(parts: readonly PartName[], ops: readonly DocOp[]): CheckContext {
  return {
    mode: "tracked",
    stamp: STAMP,
    limits: DEFAULT_LIMITS,
    declared: [],
    parts,
    decisions: [],
    comments: declared(ops),
  };
}

function statements(
  draft: DocState,
  parts: readonly PartName[],
  ops: readonly DocOp[],
): CheckStatement[] {
  return checkDraft(base, draft, [], ctx(parts, ops)).flatMap((r) => r.statements);
}

/** A planted writer: one part's text rewritten after a correct write. */
function planted(state: DocState, part: string, edit: (text: string) => string): DocState {
  const r = replaceParts(state.doc, [
    { part: part as PartName, text: edit(partText(state, part) ?? "") },
  ]);
  if (!r.ok) throw new Error(r.refusal.detail);
  return { doc: r.doc, anchors: state.anchors };
}

const written = write(base, OPS);
const id = written.ids[0] ?? "";

describe("the package check on comment writes", () => {
  it("passes on what the writer writes, with every marker closed", () => {
    const pkg = checkPackage(base, written.next, savePackage(written.next.doc), DEFAULT_LIMITS);
    expect(pkg).toEqual({ check: "package", state: "pass", statements: [] });
  });

  it("states a range start with no end", () => {
    const draft = planted(written.next, "/word/document.xml", (t) =>
      t.replace(`<w:commentRangeEnd w:id="${id}"/>`, ""),
    );
    const s = checkPackage(base, draft, savePackage(draft.doc), DEFAULT_LIMITS).statements;
    expect(s).toContainEqual({ kind: "package.marker_unclosed", marker: "comment_range", id });
  });
});

describe("scope and honesty on a comment-only turn", () => {
  it("fail honesty when the writer also changes a word without tracking it", () => {
    const draft = planted(written.next, "/word/document.xml", (t) =>
      t.replace("The memo opens here.", "The memo starts here."),
    );
    expect(statements(draft, written.parts, OPS).map((s) => s.kind)).toContain(
      "honesty.reject_differs",
    );
  });

  it("state a comment no operation declared, and one declared that is missing", () => {
    expect(statements(written.next, written.parts, OPS.slice(0, 1)).map((s) => s.kind)).toContain(
      "honesty.comment_undeclared",
    );
    const missing = statements(base, [], OPS.slice(0, 1));
    expect(missing).toContainEqual({
      kind: "honesty.comment_missing",
      anchor: last,
      text: "Shorten this.",
    });
  });
});

// Accept takes a comment with its mark, as Word does (visible.ts): only a comment whose reference sits in a deletion
// the turn's changes hold may be gone once they are accepted. Any other comment gone is stated.
describe("a comment gone once the turn's changes are accepted", () => {
  const cut: DocOp = { op: "replace_text", anchor: last, expect: "last ", replace: "" };
  /** The turn: "last " struck, then a comment of `expect`; the receipts' texts, the comment's own paragraph's too. */
  function turn(expect: string): { next: DocState; parts: PartName[]; id: string } {
    const struck = applyIn(base, [cut]);
    if (!struck.ok) throw new Error(JSON.stringify(struck.reason));
    const op: DocOp = { op: "add_comment", anchor: last, expect, text: "Shorten this." };
    const r = applyIn(struck.next, [op], "tracked", undefined, 2);
    if (!r.ok) throw new Error(JSON.stringify(r.reason));
    return {
      next: reopened(r.next),
      parts: [...new Set([...struck.effect.parts, ...r.effect.parts])],
      id: r.effect.comments[0]?.id ?? "",
    };
  }
  const accepting = (draft: DocState, parts: readonly PartName[]): CheckStatement[] => {
    const note = anchorIn(draft, "cmt", "Shorten this.");
    const ops: DocOp[] = [{ op: "add_comment", anchor: last, expect: "", text: "Shorten this." }];
    const declared = [
      { anchor: last, text: "The paragraph." },
      { anchor: note, text: "Shorten this." },
    ];
    return checkDraft(base, draft, [], { ...ctx(parts, ops), declared })
      .flatMap((r) => r.statements)
      .filter((s) => s.kind === "honesty.accept_differs");
  };

  it("states one whose reference no deletion holds", () => {
    const t = turn("paragraph");
    // Its markers moved into the struck words, its reference taken out: Accept takes it with no mark of it struck.
    const draft = planted(t.next, "/word/document.xml", (x) =>
      x
        .replace(`<w:commentRangeStart w:id="${t.id}"/>`, "")
        .replace(`<w:commentRangeEnd w:id="${t.id}"/>`, "")
        .replace(
          new RegExp(
            `<w:r>(?:<w:rPr>(?:(?!</w:rPr>).)*</w:rPr>)?<w:commentReference w:id="${t.id}"/></w:r>`,
            "su",
          ),
          "",
        )
        .replace(
          /(<w:delText[^>]*>last <\/w:delText><\/w:r>)/u,
          `$1<w:commentRangeStart w:id="${t.id}"/><w:commentRangeEnd w:id="${t.id}"/>`,
        ),
    );
    expect(accepting(draft, t.parts)).toContainEqual({
      kind: "honesty.accept_differs",
      anchor: anchorIn(draft, "cmt", "Shorten this."),
      receipt: "Shorten this.",
      got: "",
    });
  });
});
