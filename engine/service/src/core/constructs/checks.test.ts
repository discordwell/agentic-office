// The hard checks catch a construct writer that went wrong: a fill or a note written untracked in a tracked turn,
// a note id used twice, and a new part that nothing registers.
import { describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import type { ApplyOutcome, CheckContext, DocState } from "@agentic-office/contracts";
import type { DocOp } from "@agentic-office/types";
import { anchorIn, applyIn, OPEN_POLICY, openStories, STAMP } from "../comments/stories.fixture.ts";
import { checkDraft, checkPackage } from "../checks/index.ts";
import { DEFAULT_LIMITS, savePackage } from "../opc/index.ts";
import { openTemplate } from "./template.fixture.ts";

function ok(out: ApplyOutcome): Extract<ApplyOutcome, { ok: true }> {
  if (!out.ok) throw new Error(`refused: ${JSON.stringify(out.reason)}`);
  return out;
}

const TRACKED: CheckContext = {
  mode: "tracked",
  stamp: STAMP,
  limits: DEFAULT_LIMITS,
  declared: [],
  parts: [],
  decisions: [],
  comments: [],
  constructs: [],
};

const statements = (base: DocState, draft: DocState, check: string): string[] =>
  checkDraft(base, draft, [], TRACKED)
    .filter((r) => r.check === check)
    .flatMap((r) => r.statements.map((s) => s.kind));

const noted = (s: DocState): DocOp => ({
  op: "insert_note",
  anchor: anchorIn(s, "body", "Clinics shall report"),
  expect: "24 hours",
  kind: "fn",
  blocks: [{ text: "Admin. Code § 1." }],
});

/** The draft's package with one part's text changed, or removed when `edit` returns null. */
function edited(draft: DocState, name: string, edit: (text: string) => string | null): DocState {
  const files = unzipSync(savePackage(draft.doc));
  const now = edit(strFromU8(files[name] ?? new Uint8Array()));
  if (now === null) delete files[name];
  else files[name] = strToU8(now);
  return openStories(zipSync(files));
}

describe("the hard checks on construct writes", () => {
  const base = openTemplate({ styles: true });

  const untracked: [string, (s: DocState) => DocOp[]][] = [
    ["a fill", () => [{ op: "fill_slot", by: "control", name: "caseno", text: "2026-0042" }]],
    ["a note", (s) => [noted(s)]],
  ];
  for (const [name, ops] of untracked)
    it(`states ${name} written untracked in a tracked turn as honesty.reject_differs`, () => {
      const direct = ok(applyIn(base, ops(base), "direct", OPEN_POLICY));
      expect(statements(base, direct.next, "honesty")).toContain("honesty.reject_differs");
      const tracked = ok(applyIn(base, ops(base), "tracked", OPEN_POLICY));
      expect(statements(base, tracked.next, "honesty")).toEqual([]);
    });

  it("states a note id that two notes share as package.duplicate_note_id", () => {
    const draft = ok(applyIn(base, [noted(base)], "tracked", OPEN_POLICY)).next;
    const twice = edited(draft, "word/footnotes.xml", (xml) =>
      xml.replace(/(<w:footnote w:id="1">.*?<\/w:footnote>)/u, "$1$1"),
    );
    const kinds = checkPackage(base, twice, savePackage(twice.doc), DEFAULT_LIMITS).statements.map(
      (s) => s.kind,
    );
    expect(kinds).toContain("package.duplicate_note_id");
    const clean = checkPackage(base, draft, savePackage(draft.doc), DEFAULT_LIMITS);
    expect(clean.statements).toEqual([]);
  });

  const unregistered: [string, string, (xml: string) => string][] = [
    [
      "relationship",
      "word/_rels/document.xml.rels",
      (x) => x.replace(/<Relationship [^>]*footnotes"[^>]*\/>/u, ""),
    ],
    [
      "content_type",
      "[Content_Types].xml",
      (x) => x.replace(/<Override PartName="\/word\/footnotes\.xml"[^>]*\/>/u, ""),
    ],
  ];
  for (const [missing, part, edit] of unregistered)
    it(`states a new notes part with no ${missing} as package.part_unregistered`, () => {
      const draft = ok(applyIn(base, [noted(base)], "tracked", OPEN_POLICY)).next;
      const bare = edited(draft, part, edit);
      const out = checkPackage(base, bare, savePackage(bare.doc), DEFAULT_LIMITS).statements;
      expect(out).toContainEqual({
        kind: "package.part_unregistered",
        part: "/word/footnotes.xml",
        missing,
      });
    });
});
