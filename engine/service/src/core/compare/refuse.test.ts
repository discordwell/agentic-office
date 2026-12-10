// Fail closed: a version whose package or revision markup the core refuses gives a typed refusal, never a change list
// or a redline.
import type { TurnStamp } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { DEFAULT_LIMITS } from "../opc/index.ts";
import { docx, p, r } from "../wml/docx.fixture.ts";
import { body, para, versions } from "./compare.fixture.ts";
import { compareDocs, openSide } from "./compare.ts";
import { redline } from "./redline.ts";

const STAMP: TurnStamp = { author: "Mara Holtby", date: "2026-11-21T08:00:00Z" };
const by = 'w:author="Talia Ferro" w:date="2026-11-02T10:31:00Z"';

// The shapes core/revisions/read refuses: a revision with no author, and run revisions nested three deep.
const SHAPES = [
  {
    shape: "revision_without_author",
    markup: `<w:ins w:id="5" w:date="2026-11-02T10:31:00Z">${r("added ")}</w:ins>`,
  },
  {
    shape: "nested_too_deep",
    markup: `<w:ins w:id="5" ${by}><w:del w:id="6" ${by}><w:ins w:id="7" ${by}>${r("deep ")}</w:ins></w:del></w:ins>`,
  },
] as const;

describe("fail closed", () => {
  test("a version whose package does not open is refused with the package's reason", () => {
    const out = openSide("after", new Uint8Array([80, 75, 3, 4, 0, 0]), null, DEFAULT_LIMITS);
    expect(out.ok ? null : out.refusal).toMatchObject({ code: "package_refused", side: "after" });
    expect(openSide("before", docx({ body: body(["Fine."]) }), null, DEFAULT_LIMITS).ok).toBe(true);
  });

  test.each(SHAPES)(
    "$shape on either side gives a refusal, never a list or a redline",
    ({ shape, markup }) => {
      const clean = body(["Section 4.", "The hearing is on Monday.", "End."]);
      const broken = [
        para("Section 4."),
        p(r("The hearing is on "), markup, r("Monday.")),
        para("End."),
      ].join("");
      for (const [before, after, side] of [
        [broken, clean, "before"],
        [clean, broken, "after"],
      ] as const) {
        const { a, b } = versions(before, after);
        const listed = compareDocs(a, b);
        expect(listed.ok ? null : listed.refusal).toMatchObject({
          code: "unsafe_revision_shape",
          side,
          shape,
          scope: "body",
        });
        const red = redline(a, b, STAMP);
        expect(red.ok ? null : red.refusal.code).toBe("unsafe_revision_shape");
      }
    },
  );
});
