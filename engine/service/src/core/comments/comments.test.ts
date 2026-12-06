// doc.comment's operations on the core: an add writes the comment parts and the three markers, and the reader shows
// it with its quote, text, author, date and thread; a reply joins its thread; a resolve marks the thread done once;
// words that match no comment, or two threads, are refused.
import { describe, expect, it } from "vitest";
import type { DocState, TextBlock } from "@agentic-office/contracts";
import type { DocOp, PartName } from "@agentic-office/types";
import { relationshipsOf, mainDocumentPart, packagePart } from "../opc/index.ts";
import { DURABLE_LIMIT, PARA_LIMIT } from "./ids.ts";
import {
  anchorIn,
  applyIn,
  openStories,
  partText,
  reopened,
  STAMP,
  storiesDocx,
  textsOf,
} from "./stories.fixture.ts";

function written(state: DocState, ops: readonly DocOp[], mode: "tracked" | "direct" = "tracked") {
  const r = applyIn(state, ops, mode);
  if (!r.ok) throw new Error(`refused: ${JSON.stringify(r.reason)}`);
  return { ...r, next: reopened(r.next) };
}

const commented = (state: DocState, scope: "body" | "fn", text: string): TextBlock | undefined =>
  textsOf(state, scope).find((b) => b.text.includes(text));

const COMMENT_PARTS = ["comments", "commentsExtended", "commentsIds", "commentsExtensible"];

describe("add", () => {
  it("writes the comment parts, their relationships and content types into a package that had none", () => {
    const base = openStories(storiesDocx());
    const on = anchorIn(base, "body", "The memo opens");
    const { next, effect } = written(base, [
      { op: "add_comment", anchor: on, expect: "memo opens", text: "Is this the final title?" },
    ]);
    const rels = relationshipsOf(next.doc, mainDocumentPart(next.doc));
    const types = COMMENT_PARTS.map((kind) => {
      const rel = rels.find((x) => x.type.endsWith(`/${kind}`));
      return [kind, packagePart(next.doc, rel?.part ?? "")?.contentType ?? null];
    });
    expect(types).toEqual(
      COMMENT_PARTS.map((kind) => [
        kind,
        `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml`,
      ]),
    );
    expect(effect.comments).toHaveLength(1);
    expect(effect.revisions).toEqual([]);
    const block = commented(next, "body", "The memo opens");
    expect(block?.comments).toEqual([
      {
        key: `cmt:${effect.comments[0]?.id ?? ""}`,
        author: STAMP.author,
        quote: "memo opens",
        text: "Is this the final title?",
        replyTo: null,
        resolved: false,
      },
    ]);
    const main = partText(next, "/word/document.xml") ?? "";
    const id = effect.comments[0]?.id ?? "";
    for (const m of ["commentRangeStart", "commentRangeEnd", "commentReference"])
      expect(main).toContain(`<w:${m} w:id="${id}"/>`);
    expect(partText(next, "/word/comments.xml")).toContain(`w:date="${STAMP.date}"`);
  });

  it("puts the comment on a note's text, and the note keeps its number first", () => {
    const base = openStories(storiesDocx());
    const on = anchorIn(base, "fn", "See rule");
    const { next } = written(base, [
      { op: "add_comment", anchor: on, expect: "rule 14-220", text: "Cite the 2026 version." },
    ]);
    const note = commented(next, "fn", "See rule");
    expect(note?.text.startsWith("⟦fn 1⟧")).toBe(true);
    expect(note?.comments.map((c) => c.quote)).toEqual(["rule 14-220"]);
  });

  // LibreOffice 24.2 finds a comment through the relationships of the part that holds its reference, and does not
  // load a file whose note part has none.
  it.each([
    ["fn", "See rule", "rule 14-220", "/word/footnotes.xml"],
    ["en", "The endnote", "endnote", "/word/endnotes.xml"],
  ] as const)(
    "relates the comments part, once, from the %s part that holds a comment and its reply",
    (scope, block, words, part) => {
      const base = openStories(storiesDocx());
      const on = anchorIn(base, scope, block);
      const first = written(base, [
        { op: "add_comment", anchor: on, expect: words, text: "Cite it." },
      ]).next;
      const { next } = written(first, [
        { op: "reply_comment", anchor: on, comment: "Cite it.", text: "Done." },
      ]);
      const comments = (state: DocState, from: PartName) =>
        relationshipsOf(state.doc, from)
          .filter((x) => x.type.endsWith("/relationships/comments"))
          .map((x) => x.part);
      const main = comments(next, mainDocumentPart(next.doc));
      expect(main).toHaveLength(1);
      expect(comments(first, part as PartName)).toEqual(main);
      expect(comments(next, part as PartName)).toEqual(main);
    },
  );

  it("keeps new paraIds below 0x80000000 and durableIds below 0x7FFFFFFF, each unique, above every comment id", () => {
    const base = openStories(storiesDocx({ thread: true }));
    const on = anchorIn(base, "body", "The last paragraph");
    const { next, effect } = written(base, [
      { op: "add_comment", anchor: on, expect: "last", text: "One." },
      { op: "add_comment", anchor: on, expect: "paragraph", text: "Two." },
    ]);
    const all = COMMENT_PARTS.map((k) => partText(next, `/word/${k}.xml`) ?? "").join("");
    const paras = [...all.matchAll(/paraId="([0-9A-F]{8})"/gu)].map((m) => m[1] ?? "");
    const durables = [...all.matchAll(/durableId="([0-9A-F]{8})"/gu)].map((m) => m[1] ?? "");
    for (const x of paras) expect(Number.parseInt(x, 16)).toBeLessThan(PARA_LIMIT);
    for (const x of durables) expect(Number.parseInt(x, 16)).toBeLessThan(DURABLE_LIMIT);
    expect(new Set(paras.filter((x, i) => paras.indexOf(x) === i)).size).toBe(4);
    expect(new Set(durables).size).toBe(4);
    for (const c of effect.comments) expect(Number(c.id)).toBeGreaterThan(2);
  });
});

describe("people", () => {
  it("gains the turn's author once, when the package has a people part", () => {
    const base = openStories(storiesDocx({ people: true }));
    const on = anchorIn(base, "body", "The last paragraph");
    const { next } = written(base, [
      { op: "add_comment", anchor: on, expect: "last", text: "One." },
      { op: "add_comment", anchor: on, expect: "paragraph", text: "Two." },
    ]);
    const people = partText(next, "/word/people.xml") ?? "";
    expect(people.split(`w15:author="${STAMP.author}"`).length - 1).toBe(1);
    expect(people).toContain('w15:author="Legal"');
    expect(partText(openStories(storiesDocx()), "/word/people.xml")).toBeUndefined();
  });
});

describe("reply and resolve", () => {
  const base = openStories(storiesDocx({ thread: true }));
  const on = anchorIn(base, "body", "Clinics shall report");

  it("lists a reply under its thread", () => {
    const { next } = written(base, [
      { op: "reply_comment", anchor: on, comment: "rule 14-220", text: "Fixed in this draft." },
    ]);
    const listed = commented(next, "body", "Clinics shall report")?.comments ?? [];
    expect(listed.map((c) => [c.text, c.replyTo])).toEqual([
      ["Check against rule 14-220.", null],
      ["Agreed, it says 48.", "cmt:1"],
      ["Fixed in this draft.", "cmt:1"],
    ]);
  });

  it("shows a resolved thread as resolved, and a second resolve changes nothing", () => {
    const { next } = written(base, [
      { op: "resolve_comment", anchor: on, comment: "Check against" },
    ]);
    const listed = commented(next, "body", "Clinics shall report")?.comments ?? [];
    expect(listed.every((c) => c.resolved)).toBe(true);
    const again = applyIn(next, [{ op: "resolve_comment", anchor: on, comment: "rule" }]);
    expect(again.ok ? null : again.reason).toEqual({
      code: "no_change",
      index: 0,
      why: "already_resolved",
    });
  });

  it("refuses words that match no comment, listing the block's comments", () => {
    const r = applyIn(base, [{ op: "reply_comment", anchor: on, comment: "budget", text: "x" }]);
    expect(r.ok ? null : r.reason).toMatchObject({
      code: "comment_not_found",
      anchor: on,
      comment: "budget",
      listed: [
        { key: "cmt:1", author: "Legal", text: "Check against rule 14-220." },
        { key: "cmt:2", author: "Jane Doe", text: "Agreed, it says 48." },
      ],
    });
  });

  it("refuses words that match two threads unless occurrence picks one", () => {
    const two = written(base, [
      { op: "add_comment", anchor: on, expect: "within", text: "Agreed on hours." },
    ]).next;
    const r = applyIn(two, [{ op: "resolve_comment", anchor: on, comment: "Agreed" }]);
    expect(r.ok ? null : r.reason.code).toBe("ambiguous_occurrence");
    const picked = applyIn(two, [
      { op: "resolve_comment", anchor: on, comment: "Agreed", occurrence: 2 },
    ]);
    expect(picked.ok).toBe(true);
  });
});
