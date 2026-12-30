// Where no comment can stand: a span that cuts an atom, and a header, a footer or the comments themselves.
import type { DocOp } from "@agentic-office/types";
import { describe, expect, it } from "vitest";
import type { DocState, RefusalReason } from "@agentic-office/contracts";
import { reasonLines } from "@agentic-office/contracts/results";
import { anchorIn, applyIn, openStories, p, r, storiesDocx } from "./stories.fixture.ts";

const renderRefusalReason = (reason: RefusalReason): string =>
  reasonLines(reason)
    .map((l) => l.text)
    .join("\n");
const theirs = `<w:ins w:id="7" w:author="Talia Ferro" w:date="2026-11-02T10:31:00Z">${r("within 24 hours")}</w:ins>`;
const base = openStories(
  storiesDocx({ thread: true, body: p(r("Report "), theirs, r(" each day.")) }),
);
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
});

describe("a comment's block", () => {
  it("may not be in a header or a footer: Word holds no comments there", () => {
    for (const scope of ["hdr1", "ftr1"] as const) {
      const reason = refused(base, [add(anchorIn(base, scope, ""), "e")]);
      expect(reason).toMatchObject({
        code: "invalid_input",
        issues: [{ path: "comments[0].anchor" }],
      });
      expect(renderRefusalReason(reason)).toContain("header or footer");
    }
  });
});

