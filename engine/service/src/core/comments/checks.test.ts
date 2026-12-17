// The hard checks on comment writes. Every marker the writer adds closes and every id it adds is unique and in range;
// planted writers that break each give the package statement. A comment-only turn passes change mode, scope and
// honesty; a writer that also changes a word fails change mode; another author's thread changes only by the turn's
// own reply or resolve.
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

  it("states a duplicated comment id", () => {
    const draft = planted(written.next, "/word/comments.xml", (t) =>
      t.replace(/(<w:comment w:id="1"[^>]*>.*?<\/w:comment>)/su, "$1$1"),
    );
    const s = checkPackage(base, draft, savePackage(draft.doc), DEFAULT_LIMITS).statements;
    expect(s).toContainEqual({ kind: "package.duplicate_id", idKind: "comment", id: "1" });
  });

  it("states a durableId of 0x7FFFFFFF", () => {
    const draft = planted(written.next, "/word/commentsIds.xml", (t) =>
      t.replace(/w16cid:durableId="(?!0000AB)[0-9A-F]{8}"/u, 'w16cid:durableId="7FFFFFFF"'),
    );
    const s = checkPackage(base, draft, savePackage(draft.doc), DEFAULT_LIMITS).statements;
    expect(s).toContainEqual({
      kind: "package.id_out_of_range",
      idKind: "durable",
      id: "7FFFFFFF",
    });
  });
});

describe("scope and honesty on a comment-only turn", () => {
  it("pass in tracked mode", () => {
    const results = checkDraft(base, written.next, [], ctx(written.parts, OPS));
    expect(results.map((r) => [r.check, r.state])).toEqual([
      ["package", "pass"],
      ["honesty", "pass"],
      ["scope", "pass"],
      ["round_trip", "pass"],
    ]);
  });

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

  it("state a comment listed under a block no operation names", () => {
    const moved = OPS.map((op) =>
      op.op === "add_comment" && op.anchor === last ? { ...op, anchor: thread } : op,
    );
    expect(statements(written.next, written.parts, moved).map((s) => s.kind)).toContain(
      "scope.unreceipted_change",
    );
  });
});

describe("another author's thread", () => {
  const element = (state: DocState, part: string, pattern: RegExp): string[] =>
    (partText(state, part) ?? "").match(pattern) ?? [];
  const THEIRS = /<w:comment w:id="[12]".*?<\/w:comment>/gsu;
  const EX = /<w15:commentEx w15:paraId="1A2B3C0[12]"[^>]*\/>/gu;

  it("is byte for byte equal when the turn comments elsewhere", () => {
    expect(element(written.next, "/word/comments.xml", THEIRS)).toEqual(
      element(base, "/word/comments.xml", THEIRS),
    );
    expect(element(written.next, "/word/commentsExtended.xml", EX)).toEqual(
      element(base, "/word/commentsExtended.xml", EX),
    );
  });

  it("changes only its done flags when the turn resolves it", () => {
    const ops: DocOp[] = [{ op: "resolve_comment", anchor: thread, comment: "rule 14-220" }];
    const resolved = write(base, ops);
    expect(element(resolved.next, "/word/comments.xml", THEIRS)).toEqual(
      element(base, "/word/comments.xml", THEIRS),
    );
    expect(
      element(resolved.next, "/word/commentsExtended.xml", EX).map((x) =>
        x.replace('w15:done="1"', 'w15:done="0"'),
      ),
    ).toEqual(element(base, "/word/commentsExtended.xml", EX));
    expect(statements(resolved.next, resolved.parts, ops)).toEqual([]);
    expect(statements(resolved.next, resolved.parts, [])).toContainEqual({
      kind: "honesty.comment_changed",
      comment: "cmt:1",
      what: "resolved",
    });
  });

  it("is stated when a writer rewrites its text", () => {
    const draft = planted(written.next, "/word/comments.xml", (t) =>
      t.replace("Agreed, it says 48.", "Agreed."),
    );
    expect(statements(draft, written.parts, OPS)).toContainEqual({
      kind: "honesty.comment_changed",
      comment: "cmt:2",
      what: "text",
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

  it("passes one whose reference its deletion holds", () => {
    const t = turn("last");
    // ao writes the comment's end and reference after the deletion (end-after.ts), where Accept leaves the comment;
    // Word's own form has them inside it, where Accept takes it.
    const draft = planted(t.next, "/word/document.xml", (x) =>
      x.replace(
        new RegExp(
          `</w:del>(<w:commentRangeEnd w:id="${t.id}"/><w:r>(?:<w:rPr>(?:(?!</w:rPr>).)*</w:rPr>)?<w:commentReference w:id="${t.id}"/></w:r>)`,
          "u",
        ),
        "$1</w:del>",
      ),
    );
    expect(partText(draft, "/word/document.xml")).toMatch(
      new RegExp(`<w:del [^>]*>(?:(?!</w:del>).)*<w:commentReference w:id="${t.id}"/>`, "su"),
    );
    expect({ word: accepting(draft, t.parts), own: accepting(t.next, t.parts) }).toEqual({
      word: [],
      own: [],
    });
  });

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
