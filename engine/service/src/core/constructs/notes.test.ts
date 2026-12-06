// insert_note: a footnote or an endnote after the words, on a body block and a table cell's block, in
// a package with and without a notes part, in both modes. The reference follows the words, the note holds its blocks
// and links, later notes renumber, and rejecting the turn leaves no note behind.
import { describe, expect, it } from "vitest";
import type { ApplyOutcome, DocState } from "@agentic-office/contracts";
import type { DocOp, RevisionKey } from "@agentic-office/types";
import {
  anchorIn,
  applyIn,
  OPEN_POLICY,
  partText,
  reopened,
  textsOf,
} from "../comments/stories.fixture.ts";
import { checkPackage } from "../checks/index.ts";
import { verifyEffect } from "../guard/index.ts";
import { DEFAULT_LIMITS, savePackage } from "../opc/index.ts";
import { decideRevisions } from "../revisions/write/index.ts";
import { openTemplate, p, r } from "./template.fixture.ts";

function ok(out: ApplyOutcome): Extract<ApplyOutcome, { ok: true }> {
  if (!out.ok) throw new Error(`refused: ${JSON.stringify(out.reason)}`);
  return out;
}
function decided(
  state: DocState,
  keys: readonly RevisionKey[],
  choice: "accept" | "reject",
): DocState {
  const d = decideRevisions(state, keys, choice);
  if (!d.ok) throw new Error(`decide refused ${d.key}`);
  return d.state;
}
const texts = (s: DocState, scope: "body" | "fn" | "en"): string[] =>
  textsOf(s, scope).map((b) => b.text);

const BODY =
  p(r("First rule applies.")) +
  p(r("Second rule applies."), '<w:r><w:footnoteReference w:id="1"/></w:r>') +
  `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc><w:tcPr/>${p(r("A cell cites."))}</w:tc></w:tr></w:tbl>`;

function note(
  state: DocState,
  words: string,
  kind: "fn" | "en",
  text: string,
  link?: string,
): DocOp {
  return {
    op: "insert_note",
    anchor: anchorIn(state, "body", words),
    expect: words,
    kind,
    blocks: [
      {
        text,
        ...(link === undefined
          ? {}
          : {
              links: [
                {
                  expect: link,
                  target: {
                    url: "https://ao.example/sources/0193a0a0-0000-7000-8000-000000000001",
                  },
                },
              ],
            }),
      },
    ],
  };
}

describe("insert_note", () => {
  for (const notes of [true, false])
    for (const mode of ["tracked", "direct"] as const)
      it(`writes a footnote and an endnote ${notes ? "into the notes parts" : "into new notes parts"} in ${mode} mode`, () => {
        const base = openTemplate({
          notes,
          styles: true,
          body: notes ? BODY : BODY.replace('<w:r><w:footnoteReference w:id="1"/></w:r>', ""),
        });
        const ops = [
          note(base, "First rule", "fn", "Admin. Code § 1, quoted.", "Admin. Code"),
          note(base, "A cell cites", "en", "An endnote on a cell."),
        ];
        const out = ok(applyIn(base, ops, mode, OPEN_POLICY));
        expect(verifyEffect(base, reopened(out.next), out.effect)).toEqual([]);
        const body = texts(out.next, "body");
        expect(body[0]).toBe("First rule⟦fn 1⟧ applies.");
        expect(body[1]).toBe(notes ? "Second rule applies.⟦fn 2⟧" : "Second rule applies.");
        expect(texts(out.next, "fn")).toContain("⟦fn 1⟧ Admin. Code § 1, quoted.");
        expect(texts(out.next, "en")).toContain("⟦en 1⟧ An endnote on a cell.");
        const fnXml = partText(out.next, "/word/footnotes.xml") ?? "";
        expect(fnXml).toMatch(/<w:hyperlink r:id="rId\d+" w:history="1">/u);
        const rels = partText(out.next, "/word/_rels/footnotes.xml.rels") ?? "";
        expect(rels).toContain(
          'Target="https://ao.example/sources/0193a0a0-0000-7000-8000-000000000001" TargetMode="External"',
        );
        expect(partText(out.next, "/word/_rels/document.xml.rels") ?? "").not.toContain(
          "ao.example",
        );
        expect(partText(out.next, "/[Content_Types].xml")).toContain(
          'PartName="/word/footnotes.xml"',
        );
        expect(partText(out.next, "/word/_rels/document.xml.rels")).toMatch(
          /relationships\/footnotes" Target="footnotes.xml"/u,
        );
        const pkg = checkPackage(base, out.next, savePackage(out.next.doc), DEFAULT_LIMITS);
        expect(pkg.statements).toEqual([]);
        // Direct mode has no revisions left to decide, so the drafts stay as they are.
        const back = decided(out.next, out.effect.revisions, "reject");
        const want = mode === "tracked" ? base : out.next;
        expect(texts(back, "body")).toEqual(texts(want, "body"));
        expect(texts(back, "fn")).toEqual(texts(want, "fn"));
        expect(texts(back, "en")).toEqual(texts(want, "en"));
        const accepted = decided(out.next, out.effect.revisions, "accept");
        expect(texts(accepted, "fn")).toEqual(texts(out.next, "fn"));
      });

  it("rejecting only the reference removes its note", () => {
    const base = openTemplate({ notes: true, body: BODY });
    const out = ok(
      applyIn(
        base,
        [note(base, "First rule", "fn", "Gone with its reference.")],
        "tracked",
        OPEN_POLICY,
      ),
    );
    const ref = (partText(out.next, "/word/document.xml") ?? "").match(
      /<w:ins w:id="(\d+)"[^>]*><w:r><w:rPr><w:vertAlign w:val="superscript"\/><\/w:rPr><w:footnoteReference/u,
    );
    const back = decided(out.next, [`rev:${ref?.[1] ?? ""}` as RevisionKey], "reject");
    expect(texts(back, "fn")).toEqual(texts(base, "fn"));
  });

  it("refuses a note on a footnote block, typed, writing nothing", () => {
    const base = openTemplate({ notes: true, body: BODY });
    const out = applyIn(
      base,
      [
        {
          op: "insert_note",
          anchor: anchorIn(base, "fn", "existing note"),
          expect: "existing",
          kind: "fn",
          blocks: [{ text: "x" }],
        },
      ],
      "tracked",
      OPEN_POLICY,
    );
    expect(out.ok ? null : out.reason).toMatchObject({
      code: "invalid_input",
      issues: [{ path: "ops[0].anchor" }],
    });
  });
});
