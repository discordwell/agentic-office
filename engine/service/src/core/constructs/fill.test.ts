// doc.fill's core: each fillable kind filled by name in tracked and direct mode; the placeholder
// or old value is the tracked deletion and the value the insertion, so rejecting gives the base and accepting
// gives every value with no placeholder or merge field left.
import { describe, expect, it } from "vitest";
import type { DocOp, RevisionKey } from "@agentic-office/types";
import type { ApplyOutcome, DocState } from "@agentic-office/contracts";
import {
  applyIn,
  DEFAULT_POLICY,
  OPEN_POLICY,
  partText,
  reopened,
  textsOf,
} from "../comments/stories.fixture.ts";
import { verifyEffect } from "../guard/index.ts";
import { decideRevisions } from "../revisions/write/index.ts";
import { openTemplate } from "./template.fixture.ts";

function ok(out: ApplyOutcome): Extract<ApplyOutcome, { ok: true }> {
  if (!out.ok) throw new Error(`refused: ${JSON.stringify(out.reason)}`);
  return out;
}

const fill = (
  name: string,
  value: Omit<Extract<DocOp, { op: "fill_slot" }>, "op" | "name" | "by"> & {
    by?: "control" | "merge_field";
  },
): DocOp => ({
  op: "fill_slot",
  by: value.by ?? "control",
  name,
  ...value,
});

function decided(
  state: DocState,
  effect: { revisions: readonly RevisionKey[] },
  choice: "accept" | "reject",
): DocState {
  const d = decideRevisions(state, effect.revisions, choice);
  if (!d.ok) throw new Error(`decide refused ${d.key}`);
  return d.state;
}

const bodyText = (s: DocState, scope: "body" | "hdr1" = "body"): string[] =>
  textsOf(s, scope).map((b) => b.text);

describe("fill_slot on the template's controls and merge fields", () => {
  const base = openTemplate({ styles: true });
  const ops: DocOp[] = [
    fill("client", { text: "Edda Thornvale" }),
    fill("caseno", { text: "2026-0042" }),
    fill("office", { text: "South" }),
    fill("priority", { text: "High" }),
    fill("signer", { text: "J. Doe" }),
    fill("FirstName", { by: "merge_field", text: "Ivy" }),
    fill("summary", { blocks: [{ text: "One line of summary." }, { text: "Two." }] }),
  ];

  for (const mode of ["tracked", "direct"] as const)
    it(`fills every kind in ${mode} mode, and the guard finds only what the effect declares`, () => {
      const out = ok(applyIn(base, ops, mode, OPEN_POLICY));
      expect(verifyEffect(base, reopened(out.next), out.effect)).toEqual([]);
      const texts = bodyText(out.next);
      expect(texts).toContain('Client: ⟦control "Edda Thornvale"⟧.');
      expect(texts).toContain('Case number: ⟦control "2026-0042"⟧.');
      expect(texts).toContain('Priority: ⟦control "High"⟧');
      expect(texts).toContain(
        'Signed: ⟦control "J. Doe"⟧ and ⟦control "J. Doe"⟧ and ⟦control "J. Doe"⟧',
      );
      expect(texts).toContain("Dear Ivy,");
      expect(out.effect.constructs.filter((c) => c.kind === "fill").map((c) => c.key)).toEqual([
        "client",
        "caseno",
        "office",
        "priority",
        "signer",
        "signer",
        "signer",
        "FirstName",
        "summary",
      ]);
      expect(out.effect.revisions.length === 0).toBe(mode === "direct");
    });

  it("rejecting the turn gives the base text in every story; accepting leaves no placeholder or merge field", () => {
    const out = ok(applyIn(base, ops, "tracked", OPEN_POLICY));
    expect(bodyText(decided(out.next, out.effect, "reject"))).toEqual(bodyText(base));
    const accepted = decided(out.next, out.effect, "accept");
    const xml = bodyXml(accepted);
    expect(xml).not.toContain("MERGEFIELD  FirstName");
    expect(xml).not.toContain("Click to enter a name.");
    expect(xml.match(/<w:showingPlcHdr\/>/gu)).toBeNull();
    expect(bodyText(accepted)).toContain("Dear Ivy,");
  });

  it("a placeholder's style does not reach the value, and the value keeps the merge field's formatting", () => {
    const out = ok(applyIn(base, ops, "direct", OPEN_POLICY));
    const xml = bodyXml(out.next);
    expect(xml).toMatch(/<w:r><w:t xml:space="preserve">Edda Thornvale<\/w:t><\/w:r>/u);
    expect(xml).toMatch(/<w:r><w:rPr><w:b\/><\/w:rPr><w:t xml:space="preserve">Ivy<\/w:t><\/w:r>/u);
  });

  it("occurrence fills one of three controls that share a tag", () => {
    const out = ok(
      applyIn(base, [fill("signer", { text: "Only two", occurrence: 2 })], "tracked", OPEN_POLICY),
    );
    expect(bodyText(out.next)).toContain(
      'Signed: ⟦control "Name"⟧ and ⟦control "Only two"⟧ and ⟦control "Name"⟧',
    );
  });

  it("a control in a header fills under a policy that leaves headers open, and is protected_part otherwise", () => {
    const open = ok(applyIn(base, [fill("hdrname", { text: "Iris" })], "tracked", OPEN_POLICY));
    expect(bodyText(open.next, "hdr1")).toEqual(['Memo for ⟦control "Iris"⟧']);
    const closed = applyIn(base, [fill("hdrname", { text: "Iris" })], "tracked", DEFAULT_POLICY);
    expect(closed.ok ? null : closed.reason.code).toBe("protected_part");
  });
});

function bodyXml(state: DocState): string {
  return partText(state, "/word/document.xml") ?? "";
}
