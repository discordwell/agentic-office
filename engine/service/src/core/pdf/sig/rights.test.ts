import { describe, expect, test } from "vitest";
import type { FieldModel, FormModel, SignatureModel } from "@agentic-office/contracts";
import type { AnchorId, SigKey } from "@agentic-office/types";
import { permitOf, rightsOf } from "./rights.ts";

function sig(o: Partial<SignatureModel>): SignatureModel {
  return {
    key: "12" as SigKey,
    kind: "approval",
    field: "Signature1",
    signer: null,
    when: null,
    reason: null,
    subFilter: "adbe.pkcs7.detached",
    byteRange: [0, 10, 20, 10],
    covers: { revision: 1, of: 1, whole: true },
    digest: "intact",
    docMdp: null,
    lock: null,
    usage: null,
    ...o,
  };
}
const allowed = (s: SignatureModel): string[] =>
  (["fill", "annotate", "pages", "text", "redact"] as const).filter((f) => permitOf(s, f).ok);

describe("what one signature permits", () => {
  test("an approval or a document timestamp allows fills, notes and a redaction copy", () => {
    expect(allowed(sig({}))).toEqual(["fill", "annotate", "redact"]);
    expect(allowed(sig({ kind: "doc_timestamp" }))).toEqual(["fill", "annotate", "redact"]);
    expect(permitOf(sig({}), "pages")).toEqual({ ok: false, by: "12", rule: "approval_policy" });
  });

  test("a certification allows by its P: nothing, fills, then fills and notes", () => {
    expect(allowed(sig({ kind: "certification", docMdp: 1 }))).toEqual(["redact"]);
    expect(allowed(sig({ kind: "certification", docMdp: 2 }))).toEqual(["fill", "redact"]);
    expect(allowed(sig({ kind: "certification", docMdp: 3 }))).toEqual([
      "fill",
      "annotate",
      "redact",
    ]);
    expect(permitOf(sig({ kind: "certification", docMdp: 2 }), "annotate")).toEqual({
      ok: false,
      by: "12",
      rule: "docmdp_2",
    });
  });

  test("usage rights allow what their transform parameters list", () => {
    const ur = (form: string[], annots: string[]): SignatureModel =>
      sig({
        key: "ur3" as SigKey,
        kind: "usage_rights",
        field: null,
        usage: { form, annots, signature: [] },
      });
    expect(allowed(ur(["FillIn"], ["Create"]))).toEqual(["fill", "annotate", "redact"]);
    expect(allowed(ur([], ["Delete"]))).toEqual(["redact"]);
  });

  test("a lock's /P puts the certification row of that P in force beside its own", () => {
    const lockP1 = sig({ lock: { action: "Include", fields: ["Business"], p: 1 } });
    expect(permitOf(lockP1, "fill")).toEqual({ ok: false, by: "12", rule: "docmdp_1" });
    const lockNoP = sig({ lock: { action: "Include", fields: ["Business"], p: null } });
    expect(permitOf(lockNoP, "fill").ok).toBe(true);
    const certP3LockP1 = sig({
      kind: "certification",
      docMdp: 3,
      lock: { action: "All", fields: [], p: 1 },
    });
    expect(permitOf(certP3LockP1, "annotate")).toEqual({ ok: false, by: "12", rule: "docmdp_1" });
  });
});

const field = (anchor: string, fullName: string): FieldModel =>
  ({ anchor: anchor as AnchorId, fullName }) as FieldModel;
const form = (fields: FieldModel[]): FormModel => ({ fields }) as unknown as FormModel;

describe("what a file's signatures permit together", () => {
  test("a family is allowed only when every signature allows it, and the strictest refusal is named", () => {
    const rights = rightsOf({
      signatures: [
        sig({
          key: "ur3" as SigKey,
          kind: "usage_rights",
          field: null,
          usage: { form: ["FillIn"], annots: ["Create"], signature: [] },
        }),
        sig({ key: "40" as SigKey, kind: "certification", docMdp: 2 }),
      ],
      form: null,
      permissions: null,
    });
    expect(rights.byFamily.fill.ok).toBe(true);
    expect(rights.byFamily.annotate).toEqual({ ok: false, by: "40", rule: "docmdp_2" });
    expect(rights.byFamily.pages).toEqual({ ok: false, by: "40", rule: "docmdp_2" });
  });

  test("no signature allows everything", () => {
    const rights = rightsOf({ signatures: [], form: null, permissions: null });
    expect(Object.values(rights.byFamily).every((p) => p.ok)).toBe(true);
    expect(rights.lockedFields).toEqual([]);
  });

  test("a lock names fields by full name, a parent's name taking its kids", () => {
    const f = form([
      field("aaaaaa", "Owner.Name"),
      field("bbbbbb", "Owner.Phone"),
      field("cccccc", "Total"),
    ]);
    const lock = (action: "All" | "Include" | "Exclude"): SignatureModel =>
      sig({ lock: { action, fields: ["Owner"], p: null } });
    expect(
      rightsOf({ signatures: [lock("Include")], form: f, permissions: null }).lockedFields,
    ).toEqual(["aaaaaa", "bbbbbb"]);
    expect(
      rightsOf({ signatures: [lock("Exclude")], form: f, permissions: null }).lockedFields,
    ).toEqual(["cccccc"]);
    expect(
      rightsOf({ signatures: [lock("All")], form: f, permissions: null }).lockedFields,
    ).toHaveLength(3);
  });
});
