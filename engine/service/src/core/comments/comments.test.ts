// What doc.comment writes beside the body: the comments part and its relationship, ids in Word's range, and the author in
// the people part.
import { describe, expect, it } from "vitest";
import type { DocState } from "@agentic-office/contracts";
import type { DocOp, PartName } from "@agentic-office/types";
import { relationshipsOf, mainDocumentPart } from "../opc/index.ts";
import { DURABLE_LIMIT, PARA_LIMIT } from "./ids.ts";
import { anchorIn, applyIn, openStories, partText, reopened, STAMP, storiesDocx } from "./stories.fixture.ts";

function written(state: DocState, ops: readonly DocOp[], mode: "tracked" | "direct" = "tracked") {
  const r = applyIn(state, ops, mode);
  if (!r.ok) throw new Error(`refused: ${JSON.stringify(r.reason)}`);
  return { ...r, next: reopened(r.next) };
}

const COMMENT_PARTS = ["comments", "commentsExtended", "commentsIds", "commentsExtensible"];

describe("add", () => {
  // LibreOffice 24.2 finds a comment through the relationships of the part that holds its reference, and does not
  // load a file whose note part has none.
  it("relates the comments part, once, from the part that holds a comment and its reply", () => {
    for (const [scope, block, words, part] of [
    ["fn", "See rule", "rule 14-220", "/word/footnotes.xml"],
    ["en", "The endnote", "endnote", "/word/endnotes.xml"],
  ] as const) {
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
    }
  });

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

