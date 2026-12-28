// The one way a PDF's bytes are opened: the size, the header, the core's own cross-reference reader and its
// /Encrypt check, and only then pdf-lib and PDFium. An encrypted file opens only under the standard handler at
// revision 4 with an empty user password: the core decrypts it as it reads, and pdf-lib and PDFium get its plain
// twin. Any other encrypted file is refused with its case before any engine or library sees it, and every other
// refusal at open is a typed PdfOpenRefusal.
import {
  PDF_OPEN_LIMITS,
  type EngineDoc,
  type PdfEncryptedCase,
  type PdfEngine,
  type PdfOpenRefusal,
} from "@agentic-office/contracts";
import { decryptFile, type Decrypted } from "./crypt/decrypt.ts";
import { standardHandler } from "./crypt/handler.ts";
import { objectDoc } from "./doc.ts";
import { encryptionOf, type Encryption } from "./encrypt.ts";
import type { ObjectDoc } from "./layer.ts";
import { ownBodies } from "./bodies.ts";
import { parseBodies } from "./library.ts";
import { indexOf, latin1Bytes } from "./syntax.ts";
import { keyOf, numOf, refOf } from "./value.ts";
import { readXref, type XrefChain } from "./xref.ts";

export type PdfOpenLimits = { readonly [K in keyof typeof PDF_OPEN_LIMITS]: number };
export type ObjectsOpened =
  | { readonly ok: true; readonly doc: ObjectDoc }
  | { readonly ok: false; readonly refusal: PdfOpenRefusal };
export type PdfOpened =
  | { readonly ok: true; readonly doc: ObjectDoc; readonly engine: EngineDoc }
  | { readonly ok: false; readonly refusal: PdfOpenRefusal };

const HEADER = latin1Bytes("%PDF-");

const mb = (bytes: number): string => `${Math.ceil(bytes / 100_000) / 10} MB`;

/** Why a file of so many bytes or pages is past what ao opens, in a reader's words; null when it is not. */
export function pastLimit(
  of: { readonly bytes?: number; readonly pages?: number },
  limits: PdfOpenLimits = PDF_OPEN_LIMITS,
): string | null {
  const { bytes = 0, pages = 0 } = of;
  if (bytes > limits.bytes) return `it is ${mb(bytes)}, and ao opens a PDF of up to ${mb(limits.bytes)}`;
  return pages > limits.pages ? `it has ${pages} pages, and ao opens a PDF of up to ${limits.pages} pages` : null;
}

const refuse = (
  reason: "not_pdf" | "malformed" | "too_large" | "engine_deadline",
  detail: string,
): ObjectsOpened & { ok: false } => ({
  ok: false,
  refusal: { reason, detail },
});

const shut = (e: Encryption, why: PdfEncryptedCase): ObjectsOpened & { ok: false } => ({
  ok: false,
  refusal: {
    reason: "encrypted",
    case: why,
    handler: e.handler,
    revision: e.revision,
    permissions: e.permissions,
  },
});

/** The decrypted file, or why it stays shut. A repaired chain is damaged: its objects cannot be placed to open. */
function decrypted(
  bytes: Uint8Array,
  chain: XrefChain,
  e: Encryption,
): Decrypted | (ObjectsOpened & { ok: false }) {
  const handler = standardHandler(e, chain.trailer.get("ID") ?? null);
  if (!handler.ok) return shut(e, handler.case);
  if (chain.repaired) return shut(e, "damaged");
  const read = decryptFile(bytes, chain, handler.handler);
  return typeof read === "string" ? shut(e, read) : read;
}

/** The object layer alone: what the core reads before it asks an engine anything. */
export async function openObjects(
  bytes: Uint8Array,
  limits: PdfOpenLimits = PDF_OPEN_LIMITS,
): Promise<ObjectsOpened> {
  const heavy = pastLimit({ bytes: bytes.length }, limits);
  if (heavy !== null) return refuse("too_large", heavy);
  const header = indexOf(bytes.subarray(0, 1024), HEADER);
  if (header < 0) return refuse("not_pdf", "no %PDF- header in the first 1,024 bytes");
  const chain = readXref(bytes);
  if (chain.size > limits.objects)
    return refuse("too_large", `it holds ${chain.size} objects, and ao opens a PDF of up to ${limits.objects} objects`);
  const encryption = encryptionOf(bytes, chain);
  const plain = encryption === null ? null : decrypted(bytes, chain, encryption);
  if (plain !== null && "refusal" in plain) return plain;
  let doc: ObjectDoc;
  try {
    const bodies = (chain.repaired || plain !== null ? null : ownBodies(bytes, chain)) ?? (await parseBodies(plain?.twin ?? bytes));
    // Where the chain lists too little, the numbers in use are those of the objects found.
    const size = chain.repaired ? bodies.refs().reduce((most, r) => Math.max(most, r.num + 1), chain.size) : chain.size;
    doc = objectDoc(bytes, { ...chain, size }, bodies, plain);
  } catch (error) {
    return refuse("malformed", `the objects could not be parsed: ${String(error)}`);
  }
  const root = refOf(keyOf(doc.trailer, "Root"));
  const catalog = root === null ? null : doc.get(root);
  if (catalog?.t !== "dict")
    return refuse("malformed", "the trailer's /Root names no catalog dictionary");
  const pagesRef = refOf(keyOf(catalog, "Pages"));
  const pages = numOf(keyOf(pagesRef === null ? null : doc.get(pagesRef), "Count")) ?? 0;
  const long = pastLimit({ pages }, limits);
  if (long !== null) return refuse("too_large", long);
  return { ok: true, doc };
}

/** The object layer, then PDFium under the open deadline on the bytes it may read. Neither runs on a refused file. */
export async function openPdfFile(
  bytes: Uint8Array,
  engine: PdfEngine,
  limits: PdfOpenLimits = PDF_OPEN_LIMITS,
): Promise<PdfOpened> {
  const objects = await openObjects(bytes, limits);
  if (!objects.ok) return objects;
  const opened = await engine.open(objects.doc.plain, limits.openMs);
  if ("refused" in opened) {
    if (opened.refused === "deadline")
      return refuse("engine_deadline", `PDFium did not open the file within ${limits.openMs} ms`);
    return refuse(
      "malformed",
      opened.refused === "malformed"
        ? "PDFium could not load the file"
        : "PDFium's worker ended while loading the file",
    );
  }
  const long = pastLimit({ pages: opened.pageCount }, limits);
  if (long !== null) {
    opened.close();
    return refuse("too_large", long);
  }
  return { ok: true, doc: objects.doc, engine: opened };
}
