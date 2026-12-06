// Headers, footers and notes as edit targets. Under a policy that leaves them open, the three operations apply there
// as tracked changes under the turn's stamp, and the honesty check holds on these stories: rejecting the turn's
// revisions gives the base, accepting them gives what the effect declared. Under the default policy a header or footer
// is protected_part. A note keeps its number first and its body inside it.
import { describe, expect, it } from "vitest";
import type { DocState, TurnLedger } from "@agentic-office/contracts";
import type { DocOp, DraftRev } from "@agentic-office/types";
import { shownStories } from "../checks/blocks.ts";
import { outline } from "../projection/outline.ts";
import { acceptRevisions, rejectRevisions } from "../revisions/write/index.ts";
import {
  anchorIn,
  applyIn,
  blocksOf,
  DEFAULT_POLICY,
  openStories,
  OPEN_POLICY,
  partText,
  STAMP,
  storiesDocx,
  textsOf,
  viewOfPolicy,
} from "./stories.fixture.ts";

const base = openStories(storiesDocx());
const texts = (state: DocState): string[][] =>
  (shownStories(state) ?? []).map((s) => s.map((b) => `${b.scope}:${b.text}`));

/** One edit, one insertion and one deletion in a story, each named by the text it starts from. */
function opsIn(scope: (typeof SCOPES)[number]): DocOp[] {
  switch (scope) {
    case "hdr1":
      return [
        {
          op: "replace_text",
          anchor: anchorIn(base, "hdr1", "Clinic"),
          expect: "memo",
          replace: "notice",
        },
        {
          op: "insert_blocks",
          where: "after",
          anchor: anchorIn(base, "hdr1", "Draft"),
          blocks: [{ text: "Internal" }],
        },
      ];
    case "ftr1":
      return [
        {
          op: "replace_text",
          anchor: anchorIn(base, "ftr1", "Page"),
          expect: "footer",
          replace: "foot",
        },
      ];
    case "fn":
      return [
        {
          op: "replace_text",
          anchor: anchorIn(base, "fn", "See rule"),
          expect: "14-220",
          replace: "14-221",
        },
        {
          op: "delete_blocks",
          targets: [{ anchor: anchorIn(base, "fn", "Second part"), expect: "Second" }],
        },
        {
          op: "insert_blocks",
          where: "after",
          anchor: anchorIn(base, "fn", "Second part"),
          blocks: [{ text: "Third part." }],
        },
      ];
    case "en":
      return [
        {
          op: "replace_text",
          anchor: anchorIn(base, "en", "The endnote"),
          expect: "endnote",
          replace: "closing note",
        },
      ];
  }
}

const SCOPES = ["hdr1", "ftr1", "fn", "en"] as const;
const LEDGER: TurnLedger = {
  draft: 0 as DraftRev,
  landed: 0,
  reverted: 0,
  displaced: [],
  openRefusals: [],
  unknownCalls: [],
};

describe("headers, footers and notes under a policy that leaves them open", () => {
  it.each(SCOPES)("%s takes tracked changes under the turn's stamp, and the honesty check holds", (scope) => {
    const r = applyIn(base, opsIn(scope));
    if (!r.ok) throw new Error(JSON.stringify(r.reason));
    expect(r.effect.revisions.length).toBeGreaterThan(0);
    const part = r.effect.parts[0] ?? "";
    expect(partText(r.next, part)).toContain(`w:author="${STAMP.author}" w:date="${STAMP.date}"`);
    expect(texts(rejectRevisions(r.next, r.effect.revisions))).toEqual(texts(base));
    const accepted = shownStories(acceptRevisions(r.next, r.effect.revisions))?.flat() ?? [];
    const now = new Map(accepted.map((b) => [b.anchor, b.text]));
    for (const c of r.effect.changed) expect(now.get(c.anchor)).toBe(c.after);
    for (const i of r.effect.inserted) expect(now.get(i.anchor)).toBe(i.text);
    for (const d of r.effect.deleted) expect(now.has(d.anchor)).toBe(false);
  });

  it.each(SCOPES)("%s takes the same changes in direct mode, with no revision left", (scope) => {
    const r = applyIn(base, opsIn(scope), "direct");
    if (!r.ok) throw new Error(JSON.stringify(r.reason));
    expect(r.effect.revisions).toEqual([]);
    for (const part of r.effect.parts) expect(partText(r.next, part)).not.toMatch(/<w:(ins|del) /u);
    const now = new Map((shownStories(r.next) ?? []).flat().map((b) => [b.anchor, b.text]));
    for (const c of r.effect.changed) expect(now.get(c.anchor)).toBe(c.after);
  });
});

describe("headers and footers under the default policy", () => {
  it.each(["hdr1", "ftr1"] as const)(
    "%s refuses with protected_part and writes nothing",
    (scope) => {
      const r = applyIn(base, opsIn(scope).slice(0, 1), "tracked", DEFAULT_POLICY);
      expect(r.ok ? null : r.reason).toMatchObject({
        code: "protected_part",
        part: scope === "hdr1" ? "header" : "footer",
      });
      const insert = applyIn(
        base,
        [
          {
            op: "insert_blocks",
            where: "after",
            anchor: anchorIn(base, scope, ""),
            blocks: [{ text: "x" }],
          },
        ],
        "tracked",
        DEFAULT_POLICY,
      );
      expect(insert.ok ? null : insert.reason.code).toBe("protected_part");
    },
  );

  it("the projection and the outline follow the policy", () => {
    for (const [pol, want] of [
      [DEFAULT_POLICY, { edit: false, why: "protected_part" }],
      [OPEN_POLICY, { edit: true }],
    ] as const) {
      for (const scope of ["hdr1", "ftr1"] as const)
        for (const b of blocksOf(base, scope, pol)) expect(b.editable).toEqual(want);
      const o = outline(base, viewOfPolicy(pol), LEDGER);
      expect(o.stories.find((s) => s.scope === "hdr1")?.editable).toEqual(want);
      expect(o.stories.find((s) => s.scope === "fn")?.editable).toEqual({ edit: true });
      expect(o.stories.find((s) => s.scope === "en")?.editable).toEqual({ edit: true });
    }
  });
});

describe("a note's number and its body", () => {
  const first = anchorIn(base, "fn", "See rule");
  const second = anchorIn(base, "fn", "First part");

  it("refuses an edit that drops the number, or puts text before it", () => {
    const drop = applyIn(base, [
      { op: "replace_text", anchor: first, expect: "⟦fn 1⟧ See", replace: "See" },
    ]);
    expect(drop.ok ? null : drop.reason).toMatchObject({ code: "would_drop_atom", how: "missing" });
    const before = applyIn(base, [
      { op: "replace_text", anchor: first, expect: "⟦fn 1⟧", replace: "Note ⟦fn 1⟧" },
    ]);
    expect(before.ok ? null : before.reason).toMatchObject({
      code: "would_drop_atom",
      how: "reordered",
    });
    const insert = applyIn(base, [
      { op: "insert_blocks", where: "before", anchor: second, blocks: [{ text: "x" }] },
    ]);
    expect(insert.ok ? null : insert.reason.code).toBe("invalid_input");
  });

  it("keeps a block inserted after a note's last paragraph in that note", () => {
    const r = applyIn(base, [
      {
        op: "insert_blocks",
        where: "after",
        anchor: anchorIn(base, "fn", "Second part"),
        blocks: [{ text: "Third part." }],
      },
    ]);
    if (!r.ok) throw new Error(JSON.stringify(r.reason));
    const xml = partText(r.next, "/word/footnotes.xml") ?? "";
    const note2 = xml.slice(
      xml.indexOf('w:id="2"'),
      xml.indexOf("</w:footnote>", xml.indexOf('w:id="2"')),
    );
    expect(note2).toContain("Third part.");
  });

  it("empties a note's only paragraph on a delete and keeps the note's number", () => {
    const only = anchorIn(base, "en", "The endnote");
    const r = applyIn(base, [
      { op: "delete_blocks", targets: [{ anchor: only, expect: "⟦en 1⟧" }] },
    ]);
    if (!r.ok) throw new Error(JSON.stringify(r.reason));
    expect(textsOf(r.next, "en").map((b) => [b.anchor, b.text])).toEqual([[only, "⟦en 1⟧"]]);
  });

  it("leaves the body's note numbers and the separator notes' bytes as they were", () => {
    const r = applyIn(base, opsIn("fn"));
    if (!r.ok) throw new Error(JSON.stringify(r.reason));
    const numbers = (s: DocState): string[] =>
      textsOf(s, "body").map((b) => b.text.match(/⟦(?:fn|en) \d+⟧/gu)?.join() ?? "");
    expect(numbers(r.next)).toEqual(numbers(base));
    const separators = (s: DocState): string =>
      (partText(s, "/word/footnotes.xml") ?? "").split('<w:footnote w:id="1">')[0] ?? "";
    expect(separators(r.next)).toBe(separators(base));
  });
});
