// Each refusal of a comment write: typed, never forced, and nothing written. A span that cuts an atom, an anchor in
// a header, a footer or the comments story, a comment with no text or with markup, and a batch that mixes comments
// with text changes. A span that starts or ends inside a pending change, and deleting a block that holds a comment,
// are written as Word writes them.
import type { DocOp } from "@agentic-office/types";
import { describe, expect, it } from "vitest";
import type { DocState, RefusalReason } from "@agentic-office/contracts";
import { reasonLines } from "@agentic-office/contracts/results";
import {
  anchorIn,
  applyIn,
  openStories,
  p,
  partText,
  r,
  storiesDocx,
  textsOf,
} from "./stories.fixture.ts";

const renderRefusalReason = (reason: RefusalReason): string =>
  reasonLines(reason)
    .map((l) => l.text)
    .join("\n");
const theirs = `<w:ins w:id="7" w:author="Talia Ferro" w:date="2026-11-02T10:31:00Z">${r("within 24 hours")}</w:ins>`;
const base = openStories(
  storiesDocx({ thread: true, body: p(r("Report "), theirs, r(" each day.")) }),
);
const report = anchorIn(base, "body", "Report");
const add = (anchor: string, expect: string, text = "Why?"): DocOp => ({
  op: "add_comment",
  anchor: anchor as never,
  expect,
  text,
});

function refused(state: DocState, ops: readonly DocOp[]) {
  const out = applyIn(state, ops);
  if (out.ok) throw new Error("applied, not refused");
  return out.reason;
}

describe("a comment's span", () => {
  it("may not cut an atom", () => {
    const noted = anchorIn(base, "body", "A second note");
    expect(refused(base, [add(noted, "note⟦fn")])).toMatchObject({
      code: "invalid_input",
      issues: [{ path: "comments[0].expect" }],
    });
  });

  it("starts or ends inside another author's pending change by splitting it there, and may hold all of it", () => {
    for (const words of ["24 hours each", "Report within", "within 24 hours each"]) {
      const out = applyIn(base, [add(report, words)]);
      if (!out.ok) throw new Error(JSON.stringify(out.reason));
      const block = textsOf(out.next, "body").find((b) => b.anchor === report);
      const ids = [
        ...(partText(out.next, "/word/document.xml") ?? "").matchAll(
          /<w:ins w:id="(\d+)" w:author="Talia Ferro"/gu,
        ),
      ].map((m) => m[1]);
      const halves = new Set(ids).size === ids.length ? ids.length : 0;
      expect([block?.comments[0]?.quote, halves]).toEqual([
        words,
        words === "within 24 hours each" ? 1 : 2,
      ]);
    }
  });

  it("starts inside the turn's own pending change by splitting it there", () => {
    const edited = applyIn(base, [
      { op: "replace_text", anchor: report, expect: "each day", replace: "every working day" },
    ]);
    if (!edited.ok) throw new Error(JSON.stringify(edited.reason));
    const text = textsOf(edited.next, "body").find((b) => b.anchor === report)?.text ?? "";
    expect(text).toContain("every working day");
    const out = applyIn(edited.next, [add(report, "orking day")]);
    if (!out.ok) throw new Error(JSON.stringify(out.reason));
    const block = textsOf(out.next, "body").find((b) => b.anchor === report);
    expect([block?.text, block?.comments[0]?.quote]).toEqual([text, "orking day"]);
  });
});

describe("a comment's block", () => {
  it.each(["hdr1", "ftr1"] as const)("may not be in %s: Word holds no comments there", (scope) => {
    const reason = refused(base, [add(anchorIn(base, scope, ""), "e")]);
    expect(reason).toMatchObject({
      code: "invalid_input",
      issues: [{ path: "comments[0].anchor" }],
    });
    expect(renderRefusalReason(reason)).toContain("header or footer");
  });

  it("may not be a comment's own text, and the refusal names the block its thread is listed under", () => {
    const thread = anchorIn(base, "body", "Clinics shall report");
    const own = anchorIn(base, "cmt", "Check against");
    expect(refused(base, [add(own, "Check")])).toMatchObject({
      code: "invalid_input",
      issues: [{ didYouMean: thread }],
    });
    const reply: DocOp = { op: "reply_comment", anchor: own, comment: "Check", text: "Yes." };
    expect(refused(base, [reply])).toMatchObject({ issues: [{ didYouMean: thread }] });
  });
});

describe("a comment's text and batch", () => {
  it("must hold text, and no markup", () => {
    expect(refused(base, [add(report, "Report", " ")]).code).toBe("invalid_input");
    expect(refused(base, [add(report, "Report", "See {k3f9am}")]).code).toBe("markup_in_text");
  });

  it("goes in a batch of its own", () => {
    const edit: DocOp = { op: "replace_text", anchor: report, expect: "Report", replace: "File" };
    expect(refused(base, [edit, add(report, "each day")]).code).toBe("invalid_input");
  });

  it("stays in the file when its block is deleted, its range kept and its reference run deleted", () => {
    const thread = anchorIn(base, "body", "Clinics shall report");
    const out = applyIn(base, [
      { op: "delete_blocks", targets: [{ anchor: thread, expect: "Clinics" }] },
    ]);
    if (!out.ok) throw new Error(JSON.stringify(out.reason));
    expect(partText(out.next, "/word/comments.xml")).toBe(partText(base, "/word/comments.xml"));
    const xml = partText(out.next, "/word/document.xml") ?? "";
    expect(xml).toContain('<w:commentRangeStart w:id="1"/>');
    expect(xml).toMatch(/<w:del [^>]*><w:r><w:commentReference w:id="1"\/><\/w:r><\/w:del>/u);
  });
});
