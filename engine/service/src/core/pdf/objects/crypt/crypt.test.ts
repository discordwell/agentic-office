import { describe, expect, test, vi } from "vitest";
import { zlibSync } from "fflate";
import { PDFDocument } from "@cantoo/pdf-lib";
import type { EngineDoc, PdfEngine } from "@agentic-office/contracts";
import type { ObjRef } from "@agentic-office/types";
import { checkNamedObjects, checkPrefix, checkXref } from "../checks.ts";
import type { ObjectDoc } from "../layer.ts";
import { openObjects, openPdfFile } from "../open.ts";
import { wholeOf } from "../../notes/history.ts";
import { appendByHand, lastStartxref } from "../testing/build.ts";
import {
  arrayOf,
  bytesOf,
  keyOf,
  PDF_NULL,
  pdfLatin1,
  pdfStream,
  refOf,
  sameValue,
  withKey,
  type PdfValue,
} from "../value.ts";
import {
  AES,
  AES_CLEAR_METADATA,
  AES_OBJECT_STREAMS,
  AES_USER_PASSWORD,
  APPEARANCE,
  CONTENT,
  RC4_CRYPT_FILTER,
  SIGNATURE_CONTENTS,
  XMP,
} from "./testing/vectors.ts";

const latin1 = (b: Uint8Array | null): string | null =>
  b === null ? null : Buffer.from(b).toString("latin1");
const asBytes = (text: string): Uint8Array => new Uint8Array(Buffer.from(text, "latin1"));
const contains = (hay: Uint8Array, needle: string): boolean => (latin1(hay) ?? "").includes(needle);

async function open(bytes: Uint8Array): Promise<ObjectDoc> {
  const opened = await openObjects(bytes);
  if (!opened.ok) throw new Error(JSON.stringify(opened.refusal));
  return opened.doc;
}

/** The values a person sees in the vector, reached through the catalog. */
function seen(doc: ObjectDoc) {
  const at = (v: PdfValue | null): PdfValue | null => {
    const ref = refOf(v);
    return ref === null ? v : doc.get(ref);
  };
  const decoded = (v: PdfValue | null): string | null => {
    const ref = refOf(v);
    const d = ref === null ? null : doc.decoded(ref);
    return d instanceof Uint8Array ? latin1(d) : null;
  };
  const catalog = at(keyOf(doc.trailer, "Root"));
  const form = at(keyOf(catalog, "AcroForm"));
  const field = at(arrayOf(at(keyOf(form, "Fields")))?.[0] ?? null);
  const page = at(keyOf(field, "P"));
  const info = at(keyOf(doc.trailer, "Info"));
  const sig = at(keyOf(keyOf(catalog, "Perms"), "UR3"));
  return {
    title: latin1(bytesOf(keyOf(info, "Title"))),
    name: latin1(bytesOf(keyOf(field, "T"))),
    value: latin1(bytesOf(keyOf(field, "V"))),
    tooltip: latin1(bytesOf(keyOf(field, "TU"))),
    content: decoded(keyOf(page, "Contents")),
    appearance: decoded(keyOf(keyOf(field, "AP"), "N")),
    xmp: decoded(keyOf(catalog, "Metadata")),
    signature: Buffer.from(bytesOf(keyOf(sig, "Contents")) ?? new Uint8Array(0)).toString("hex"),
    when: latin1(bytesOf(keyOf(sig, "M"))),
  };
}

const SOURCE_SEEN = {
  title: "PD24 vector",
  name: "Name",
  value: "Ada Lovelace",
  tooltip: "Your full name",
  content: CONTENT,
  appearance: APPEARANCE,
  xmp: XMP,
  signature: SIGNATURE_CONTENTS,
  when: "D:20261124120000Z",
};

describe("a file qpdf encrypted with an empty user password", () => {
  test.each([
    ["AES-128", AES, "encrypted"],
    ["AES-128 with /EncryptMetadata false", AES_CLEAR_METADATA, "plain"],
    ["AES-128 with object streams", AES_OBJECT_STREAMS, "encrypted"],
  ])("reads as its source: %s", async (_, bytes, metadata) => {
    const doc = await open(bytes);
    expect({ seen: seen(doc), encryption: doc.encryption }).toEqual({
      seen: SOURCE_SEEN,
      encryption: {
        handler: "Standard",
        revision: 4,
        strings: "aes128",
        streams: "aes128",
        metadata,
        permissions: -4,
        permits: {
          print: true,
          modify: true,
          copy: true,
          annotate: true,
          fill: true,
          extract: true,
          assemble: true,
          printHigh: true,
        },
      },
    });
  });

  test.each([
    ["AES-128", AES],
    ["object streams", AES_OBJECT_STREAMS],
  ])(
    "hands PDFium only its plain twin, the same objects under the same numbers: %s",
    async (_, bytes) => {
      const handed: Uint8Array[] = [];
      const doc: EngineDoc = {
        pageCount: 1,
        chars: () => Promise.resolve([]),
        objects: () => Promise.resolve([]),
        formFields: () => Promise.resolve([]),
        annots: () => Promise.resolve([]),
        render: () => Promise.resolve(new Uint8Array(0)),
        close: () => undefined,
      };
      const engine: PdfEngine = {
        open(b) {
          handed.push(b);
          return Promise.resolve(doc);
        },
      };
      const opened = await openPdfFile(bytes, engine);
      if (!opened.ok) throw new Error(JSON.stringify(opened.refusal));
      const twin = await open(handed[0] ?? new Uint8Array(0));
      const listed = opened.doc.refs().flatMap((r) => {
        const v = twin.get(r);
        return v === null ? [] : [[r, v] as const];
      });
      expect({
        handedPlain: handed.length === 1 && handed[0] === opened.doc.plain,
        encryptKey: keyOf(twin.trailer, "Encrypt"),
        twinEncryption: twin.encryption,
        seen: seen(twin),
        same: listed.every(([r, v]) => sameValue(v, opened.doc.get(r) ?? PDF_NULL)),
        kept: listed.length,
      }).toEqual({
        handedPlain: true,
        encryptKey: null,
        twinEncryption: null,
        seen: SOURCE_SEEN,
        same: true,
        kept: 11,
      });
    },
  );
});

/** The vector with one run of bytes replaced by another of the same length, so its offsets hold. */
function planted(from: string, to: string): Uint8Array {
  const text = latin1(AES) ?? "";
  if (from.length !== to.length || !text.includes(from)) throw new Error(`cannot plant ${from}`);
  return asBytes(text.replace(from, to));
}

/** A vector of 13 objects with an update whose object 11, the page's content, names `name` in its own /Crypt filter. */
function cryptStream(base: Uint8Array, name: string): Uint8Array {
  const data = latin1(zlibSync(asBytes(CONTENT))) ?? "";
  const body = `<< /Length ${data.length} /Filter [/Crypt /FlateDecode] /DecodeParms [<< /Name /${name} >> null] >>\nstream\n${data}\nendstream`;
  const trailer = `/Root 1 0 R /Info 2 0 R /Encrypt 12 0 R /ID [<0123456789abcdef0123456789abcdef><09516a14e15748ed58f0a933104c1b18>]`;
  return appendByHand(base, [{ num: 11, body }], trailer, lastStartxref(base), 13);
}
// The vector's one crypt filter, then the same filter beside an RC4 one, padded to the same length.
const STD_CF = "/StdCF << /AuthEvent /DocOpen /CFM /AESV2 /Length 16 >>";
const STD_AND_RC4_CF = "/StdCF << /CFM /AESV2 >> /RC4CF << /CFM /V2 >>".padEnd(STD_CF.length);

describe("an encrypted file that stays shut", () => {
  test.each([
    ["a user password", AES_USER_PASSWORD, "user_password"],
    ["RC4 through a /V2 crypt filter", RC4_CRYPT_FILTER, "rc4"],
    ["/V 2", planted("/V 4", "/V 2"), "rc4"],
    ["revision 6", planted("/R 4", "/R 6"), "revision"],
    ["an /AESV3 crypt filter", planted("/CFM /AESV2", "/CFM /AESV3"), "revision"],
    ["a crypt filter of no known method", planted("/CFM /AESV2", "/CFM /XYZV2"), "handler"],
    ["another handler", planted("/Filter /Standard", "/Filter /AdobePub"), "handler"],
    ["no /O", planted("/O <", "/Q <"), "damaged"],
    ["a filter /CF does not hold", planted("/StmF /StdCF", "/StmF /XxxCF"), "damaged"],
    [
      "a stream's /Crypt filter naming an RC4 filter of /CF",
      cryptStream(planted(STD_CF, STD_AND_RC4_CF), "RC4CF"),
      "rc4",
    ],
    ["a stream's /Crypt filter naming a filter /CF lacks", cryptStream(AES, "NoSuchCF"), "damaged"],
  ])("is refused with its case: %s, and no library or engine reads it", async (_, bytes, why) => {
    const load = vi.spyOn(PDFDocument, "load");
    const calls: number[] = [];
    const engine: PdfEngine = {
      open(b) {
        calls.push(b.length);
        return Promise.resolve({ refused: "malformed" });
      },
    };
    const opened = await openPdfFile(bytes, engine);
    expect({
      refusal: opened.ok ? null : opened.refusal,
      load: load.mock.calls.length,
      engine: calls.length,
    }).toMatchObject({ refusal: { reason: "encrypted", case: why }, load: 0, engine: 0 });
    load.mockRestore();
  });
});

const ref = (text: string): ObjRef => text as ObjRef;

describe("an update to an encrypted file", () => {
  test("seals a filled value and a new stream with the file's key, and keeps /Encrypt and /ID", async () => {
    const base = await open(AES);
    const fieldRef = ref("8 0");
    const field = base.get(fieldRef);
    if (field === null) throw new Error("no field");
    const changes = [
      {
        ref: fieldRef,
        value: withKey(field, "V", pdfLatin1("Grace Hopper")),
        why: "fill" as const,
      },
      {
        ref: "new" as const,
        value: pdfStream([], asBytes("/Tx BMC (Grace Hopper) Tj EMC")),
        why: "fill" as const,
      },
    ];
    const { bytes, added } = base.append(changes);
    const next = await open(bytes);
    const tail = bytes.subarray(AES.length);
    const newRef = added[0] ?? ref("0 0");
    expect({
      value: latin1(bytesOf(keyOf(next.get(fieldRef), "V"))),
      stream: latin1(next.raw(newRef)),
      plainInTail: contains(tail, "Grace Hopper"),
      encrypt: keyOf(next.trailer, "Encrypt"),
      id: keyOf(next.trailer, "ID"),
      checks: [
        checkPrefix(base.bytes, bytes),
        checkNamedObjects(base, next, changes, added),
        checkXref(base, next),
      ],
    }).toEqual({
      value: "Grace Hopper",
      stream: "/Tx BMC (Grace Hopper) Tj EMC",
      plainInTail: false,
      encrypt: keyOf(base.trailer, "Encrypt"),
      id: keyOf(base.trailer, "ID"),
      checks: [{ ok: true }, { ok: true }, { ok: true }],
    });
  });

  test.each([
    ["AES-128", AES],
    ["AES-128 with /EncryptMetadata false", AES_CLEAR_METADATA],
    ["object streams", AES_OBJECT_STREAMS],
  ])(
    "written whole, keeps its encryption: every value sealed with its key, /Encrypt and /ID kept: %s",
    async (_, bytes) => {
      const base = await open(bytes);
      const whole = await wholeOf(base);
      if (whole === null) throw new Error("the file written whole did not read back");
      const next = await open(whole);
      expect({
        seen: seen(next),
        encryption: next.encryption,
        encrypt: keyOf(next.trailer, "Encrypt"),
        id: keyOf(next.trailer, "ID"),
        revisions: next.revisions.length,
        plain: [CONTENT, "Ada Lovelace", "PD24 vector"].filter((t) => contains(whole, t)),
      }).toEqual({
        seen: SOURCE_SEEN,
        encryption: base.encryption,
        encrypt: keyOf(base.trailer, "Encrypt"),
        id: keyOf(base.trailer, "ID"),
        revisions: 1,
        plain: [],
      });
    },
  );
});

describe("a stream's own /Crypt filter", () => {
  test("names its method: an /Identity stream is read as stored, its /Crypt filter taken off", async () => {
    const data = zlibSync(asBytes(CONTENT));
    const body = `<< /Length ${data.length} /Filter [/Crypt /FlateDecode] /DecodeParms [<< /Name /Identity >> null] >>\nstream\n`;
    const head = await open(AES);
    const trailer = `/Root 1 0 R /Info 2 0 R /Encrypt 12 0 R /ID [<0123456789abcdef0123456789abcdef><09516a14e15748ed58f0a933104c1b18>]`;
    const update = appendByHand(
      AES,
      [{ num: 11, body: `${body}${latin1(data) ?? ""}\nendstream` }],
      trailer,
      lastStartxref(AES),
      head.xref.size,
    );
    const doc = await open(update);
    const value = doc.get(ref("11 0"));
    expect({
      seen: seen(doc).content,
      filter: keyOf(value, "Filter"),
      parms: keyOf(value, "DecodeParms"),
    }).toEqual({
      seen: CONTENT,
      filter: { t: "name", v: "FlateDecode" },
      parms: null,
    });
  });
});
