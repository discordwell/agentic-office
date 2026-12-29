// A PDF locked with an empty password for its readers: read as the file it was made from, changed and written whole
// under its own key, and never handed on with a word of it plain. One of another lock stays shut, and says which.
import { expect, test } from "vitest";
import type { EngineDoc, PdfEngine } from "@agentic-office/contracts";
import type { ObjRef } from "@agentic-office/types";
import { wholeOf } from "../../notes/history.ts";
import { opened } from "../../testing/form.ts";
import { checkNamedObjects, checkPrefix, checkXref } from "../checks.ts";
import type { ObjectDoc } from "../layer.ts";
import { openPdfFile } from "../open.ts";
import { appendByHand, lastStartxref } from "../testing/build.ts";
import { arrayOf, bytesOf, keyOf, pdfLatin1, pdfStream, refOf, withKey, type PdfValue } from "../value.ts";
import { AES, AES_CLEAR_METADATA, AES_OBJECT_STREAMS, AES_USER_PASSWORD, APPEARANCE, CONTENT, RC4_CRYPT_FILTER, SIGNATURE_CONTENTS, XMP } from "./testing/vectors.ts";

const latin1 = (b: Uint8Array | null): string => Buffer.from(b ?? []).toString("latin1");
const asBytes = (text: string): Uint8Array => new Uint8Array(Buffer.from(text, "latin1"));

/** What a person sees in the file, found from its catalog. */
function seen(doc: ObjectDoc): unknown {
  const at = (v: PdfValue | null): PdfValue | null => {
    const ref = refOf(v);
    return ref === null ? v : doc.get(ref);
  };
  const decoded = (v: PdfValue | null): string => {
    const ref = refOf(v);
    const d = ref === null ? null : doc.decoded(ref);
    return d instanceof Uint8Array ? latin1(d) : "";
  };
  const catalog = at(keyOf(doc.trailer, "Root"));
  const field = at(arrayOf(at(keyOf(at(keyOf(catalog, "AcroForm")), "Fields")))?.[0] ?? null);
  const signature = bytesOf(keyOf(at(keyOf(keyOf(catalog, "Perms"), "UR3")), "Contents"));
  return [
    latin1(bytesOf(keyOf(at(keyOf(doc.trailer, "Info")), "Title"))),
    latin1(bytesOf(keyOf(field, "V"))),
    decoded(keyOf(at(keyOf(field, "P")), "Contents")),
    decoded(keyOf(keyOf(field, "AP"), "N")),
    decoded(keyOf(catalog, "Metadata")),
    Buffer.from(signature ?? []).toString("hex"),
  ];
}
const SEEN = ["PD24 vector", "Ada Lovelace", CONTENT, APPEARANCE, XMP, SIGNATURE_CONTENTS];

test.each([
  ["its text and streams", AES],
  ["all but its metadata", AES_CLEAR_METADATA],
  ["its objects in streams", AES_OBJECT_STREAMS],
])("a file locked in %s reads as it was made, and is written anew under the same lock", async (_, bytes) => {
  const doc = await opened(bytes);
  expect(seen(doc)).toEqual(SEEN);
  expect(doc.encryption).toMatchObject({ revision: 4, strings: "aes128", permissions: -4 });
  const whole = await wholeOf(doc);
  if (whole === null) throw new Error("does not read back");
  const next = await opened(whole);
  expect(seen(next)).toEqual(SEEN);
  expect([next.encryption, keyOf(next.trailer, "Encrypt"), next.revisions.length]).toEqual([doc.encryption, keyOf(doc.trailer, "Encrypt"), 1]);
  for (const plain of ["PD24 vector", "Ada Lovelace", CONTENT]) expect(latin1(whole)).not.toContain(plain);
});

test("a change of a locked file is written under its key", async () => {
  const base = await opened(AES);
  const at = "8 0" as ObjRef;
  const changes = [
    { ref: at, value: withKey(base.get(at) ?? pdfLatin1(""), "V", pdfLatin1("Grace Hopper")), why: "fill" as const },
    { ref: "new" as const, value: pdfStream([], asBytes("(Grace Hopper) Tj")), why: "fill" as const },
  ];
  const { bytes, added } = base.append(changes);
  const next = await opened(bytes);
  expect([latin1(bytesOf(keyOf(next.get(at), "V"))), latin1(next.raw(added[0] ?? at))]).toEqual(["Grace Hopper", "(Grace Hopper) Tj"]);
  expect(latin1(bytes.subarray(AES.length))).not.toContain("Grace Hopper");
  expect([checkPrefix(base.bytes, bytes), checkNamedObjects(base, next, changes, added), checkXref(base, next)].every((c) => c.ok)).toBe(true);
});

test("a stream that says it is not locked is read as it stands", async () => {
  const body = `<< /Length ${CONTENT.length} /Filter [/Crypt] /DecodeParms [<< /Name /Identity >>] >>\nstream\n${CONTENT}\nendstream`;
  const trailer = "/Root 1 0 R /Info 2 0 R /Encrypt 12 0 R /ID [<0123456789abcdef0123456789abcdef><09516a14e15748ed58f0a933104c1b18>]";
  expect(seen(await opened(appendByHand(AES, [{ num: 11, body }], trailer, lastStartxref(AES), 13)))).toEqual(SEEN);
});

/** The file with one run of its bytes for another as long. */
const planted = (from: string, to: string): Uint8Array => asBytes(latin1(AES).replace(from, to));

test("a file with a password, or under a lock that is not read here, stays shut, and the page reader never gets it", async () => {
  for (const [bytes, why] of [
    [AES_USER_PASSWORD, "user_password"],
    [RC4_CRYPT_FILTER, "rc4"],
    [planted("/R 4", "/R 6"), "revision"],
    [planted("/Filter /Standard", "/Filter /AdobePub"), "handler"],
    [planted("/O <", "/Q <"), "damaged"],
  ] as const) {
    let calls = 0;
    const engine: PdfEngine = {
      open: () => {
        calls++;
        return Promise.resolve({ refused: "malformed" });
      },
    };
    expect(await openPdfFile(bytes, engine)).toMatchObject({ ok: false, refusal: { reason: "encrypted", case: why } });
    expect(calls).toBe(0);
  }
});

test("the page reader gets a locked file unlocked, with the same objects", async () => {
  const handed: Uint8Array[] = [];
  const o = await openPdfFile(AES, {
    open: (b) => {
      handed.push(b);
      return Promise.resolve({ pageCount: 1 } as EngineDoc);
    },
  });
  const twin = await opened(handed[0] ?? new Uint8Array());
  expect([o.ok, twin.encryption, seen(twin)]).toEqual([true, null, SEEN]);
});
