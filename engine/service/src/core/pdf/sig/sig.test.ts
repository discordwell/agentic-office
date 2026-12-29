// A signature of a PDF: whether the bytes it signs are as they were, who signed, and what it and the file's own lock
// leave a person to change.
import { createHash } from "node:crypto";
import { expect, test } from "vitest";
import type { FieldModel, FormModel, SignatureModel } from "@agentic-office/contracts";
import { permitsOf } from "@agentic-office/contracts";
import type { AnchorId, SigKey } from "@agentic-office/types";
import { buildPdf, formObjects } from "../objects/testing/build.ts";
import { terminalFields } from "../read/index.ts";
import { opened } from "../testing/form.ts";
import { readCms } from "./cms.ts";
import { checkDigest } from "./digest.ts";
import { rightsOf } from "./rights.ts";
import { readSignatures } from "./signatures.ts";
import { detachedCms, SHA1, SHA256 } from "./testing/cms.ts";

const sha = (alg: string, b: Uint8Array): Uint8Array => new Uint8Array(createHash(alg).update(b).digest());

test("a signature is whole while no byte it signs has changed, and one of a kind that is not read here is told as not checked", () => {
  const file = Uint8Array.from({ length: 400 }, (_, i) => (i * 7) & 0xff);
  const range = [0, 100, 300, 100] as const;
  const signed = new Uint8Array([...file.subarray(0, 100), ...file.subarray(300, 400)]);
  const cms = detachedCms({ digestOid: SHA256, messageDigest: sha("sha256", signed), signer: "Tolvey County Clerk" });
  const changed = (at: number): Uint8Array => file.map((b, i) => (i === at ? b ^ 1 : b));
  const verdict = (of: Uint8Array, contents = cms, over: readonly [number, number, number, number] = range, kind = "adbe.pkcs7.detached"): string => checkDigest(of, over, kind, contents).verdict;
  expect([verdict(file), verdict(changed(200)), verdict(changed(50)), verdict(file, cms, [0, 100, 300, 200])]).toEqual(["intact", "intact", "broken", "broken"]);
  const stamp = (of: Uint8Array): Uint8Array => detachedCms({ digestOid: SHA256, messageDigest: sha("sha256", new Uint8Array(3)), tst: { imprintOid: SHA256, imprint: sha("sha256", of) } });
  expect([signed, new Uint8Array(1)].map((of) => verdict(file, stamp(of), range, "ETSI.RFC3161"))).toEqual(["intact", "broken"]);
  expect(verdict(file, detachedCms({ digestOid: SHA1, messageDigest: sha("sha1", signed) }))).toBe("not_checked");
  expect(verdict(file, new Uint8Array(8), range, "adbe.x509.rsa_sha1")).toBe("not_checked");
  expect(readCms(new Uint8Array([...cms, ...new Uint8Array(64)]))?.signer).toBe("Tolvey County Clerk");
});

const sig = (o: Partial<SignatureModel>): SignatureModel => ({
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
});
const FAMILIES = ["fill", "annotate", "pages", "text", "redact"] as const;
const rights = (signatures: readonly SignatureModel[], permissions: number | null = null) => rightsOf({ signatures, form: null, permissions: permissions === null ? null : { by: "40" as SigKey, permits: permitsOf(permissions) } }).byFamily;
const free = (...of: Parameters<typeof rights>): string => FAMILIES.filter((f) => rights(...of)[f].ok).join(" ");

test("what may be changed is what every signature and the file's own lock leave, and the refusal names the one that forbids", () => {
  const locks = (p: 1 | null): SignatureModel => sig({ lock: { action: "Include", fields: ["Total"], p } });
  for (const [signatures, permissions, may] of [
    [[], null, "fill annotate pages text redact"],
    [[sig({})], null, "fill annotate redact"],
    [[sig({ kind: "certification", docMdp: 1 })], null, "redact"],
    [[sig({ kind: "certification", docMdp: 2 })], null, "fill redact"],
    [[sig({ kind: "certification", docMdp: 3 })], null, "fill annotate redact"],
    [[sig({ kind: "usage_rights", field: null, usage: { form: ["FillIn"], annots: [], signature: [] } })], null, "fill redact"],
    [[locks(1)], null, "redact"],
    [[locks(null)], null, "fill annotate redact"],
  ] as const)
    expect(free(signatures, permissions)).toBe(may);
  // Of the lock's bits, 9 lets a person fill in, and 6 fill in and mark (ISO 32000-1, table 22).
  expect([0, 1 << 8, 1 << 5].map((bits) => [rights([], bits).fill.ok, rights([], bits).annotate.ok])).toEqual([[false, false], [true, false], [true, true]]);
  expect(rights([sig({}), sig({ key: "13" as SigKey, kind: "certification", docMdp: 2 })]).annotate).toEqual({ ok: false, by: "13", rule: "docmdp_2" });
  expect(rights([sig({ kind: "certification", docMdp: 2 })], 1 << 8).annotate).toEqual({ ok: false, by: "40", rule: "permissions" });
});

test("a signature locks the fields it names, all of them or all others, and a name takes the fields in it", () => {
  const fields = ["Owner.Name", "Owner.Phone", "Total"].map((fullName) => ({ anchor: fullName as AnchorId, fullName }) as FieldModel);
  const locked = (action: "All" | "Include" | "Exclude"): readonly string[] => rightsOf({ signatures: [sig({ lock: { action, fields: ["Owner"], p: null } })], form: { fields } as unknown as FormModel, permissions: null }).lockedFields;
  expect([locked("Include"), locked("Exclude"), locked("All").length]).toEqual([["Owner.Name", "Owner.Phone"], ["Total"], 3]);
});

test("a lock that the signature leaves without its level has the level of its field", async () => {
  const doc = await opened(
    buildPdf(
      [
        ...formObjects("Ada").map((o) => (o.num === 5 ? { num: 5, body: "<< /Fields [4 0 R 10 0 R] /SigFlags 3 >>" } : o)),
        { num: 10, body: "<< /FT /Sig /T (Clerk) /V 11 0 R /Lock << /Type /SigFieldLock /Action /Include /Fields [(Total)] /P 1 >> /Rect [0 0 0 0] /Subtype /Widget >>" },
        { num: 11, body: "<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached /Reference [<< /Type /SigRef /TransformMethod /FieldMDP /TransformParams << /Type /TransformParams /Action /Include /Fields [(Total)] /V /1.2 >> >>] /Contents <00> /ByteRange [0 1 2 3] >>" },
      ],
      "/Root 1 0 R",
    ),
  );
  const [s] = readSignatures(doc, terminalFields(doc));
  expect(s?.lock).toEqual({ action: "Include", fields: ["Total"], p: 1 });
});
