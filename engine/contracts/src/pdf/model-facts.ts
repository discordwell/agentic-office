// The PDF model's facts that a contracts file names: the open refusal and its limits, fonts, signatures, notes, the
// outline, attachments, tags, hidden and kept facts, and a redaction mark.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type {
  AnchorId,
  MarkTarget,
  NoteInk,
  ObjRef,
  PageKey,
  Rect,
  SigKey,
} from "@agentic-office/types";
import { AnchorIdSchema, PageKeySchema } from "../schemas.ts";
import { RectSchema } from "./model-values.ts";
import { MarkTargetSchema } from "./ops.ts";

/**
 * Why an encrypted file stays shut: the empty password does not open it, it uses RC4, it is revision 5 or 6
 * (AES-256), its /Filter or a crypt filter's /CFM is one this build does not read, or its encryption dictionary lacks
 * an entry the standard handler needs.
 */
export type PdfEncryptedCase = "user_password" | "rc4" | "revision" | "handler" | "damaged";
/** Refused at open, before any engine sees the bytes. encrypted: its case, and /Filter, /R and /P as stored. */
export type PdfOpenRefusal =
  | {
      readonly reason: "encrypted";
      readonly case: PdfEncryptedCase;
      readonly handler: string;
      readonly revision: number;
      readonly permissions: number;
    }
  | {
      readonly reason: "not_pdf" | "malformed" | "too_large" | "engine_deadline";
      readonly detail: string;
    };
/** Each case in a person's words, after "This PDF is encrypted, and". */
export const PDF_ENCRYPTED_WORDS: { readonly [K in PdfEncryptedCase]: string } = {
  user_password: "opening it needs a password",
  rc4: "it uses RC4, an older cipher this build does not read",
  revision: "it uses AES-256 (revision 5 or 6), which this build does not read yet",
  handler: "it is locked by a method other than a password, which this build does not read",
  damaged: "its encryption dictionary is damaged",
};
/**
 * What /P permits, by name (ISO 32000-1 Table 22, bits 3 to 6 and 9 to 12, for revision 3 and later), each bit alone.
 * Table 22 lets bit 6, annotate, fill forms too, so a gate reads fill || annotate.
 */
export interface PdfPermits {
  readonly print: boolean;
  readonly modify: boolean;
  readonly copy: boolean;
  readonly annotate: boolean;
  readonly fill: boolean;
  readonly extract: boolean;
  readonly assemble: boolean;
  readonly printHigh: boolean;
}
/** An encrypted file the core opened: the standard handler at revision 4, read with an empty password. */
export interface PdfEncryption {
  readonly handler: "Standard";
  readonly revision: 4;
  /** AES-128 where /StrF or /StmF names an AESV2 filter, none where it names /Identity. */
  readonly strings: "aes128" | "none";
  readonly streams: "aes128" | "none";
  /** /EncryptMetadata false leaves the metadata stream plain. */
  readonly metadata: "encrypted" | "plain";
  /** /P as stored. */
  readonly permissions: number;
  readonly permits: PdfPermits;
}

const bit = (p: number, n: number): boolean => ((p >>> 0) & (1 << (n - 1))) !== 0;
export function permitsOf(permissions: number): PdfPermits {
  return {
    print: bit(permissions, 3),
    modify: bit(permissions, 4),
    copy: bit(permissions, 5),
    annotate: bit(permissions, 6),
    fill: bit(permissions, 9),
    extract: bit(permissions, 10),
    assemble: bit(permissions, 11),
    printHigh: bit(permissions, 12),
  };
}
/** Estimates, not measured limits. */
export const PDF_OPEN_LIMITS: {
  readonly bytes: 150_000_000;
  readonly pages: 3_000;
  readonly objects: 2_000_000;
  readonly openMs: 20_000;
} = { bytes: 150_000_000, pages: 3_000, objects: 2_000_000, openMs: 20_000 };

/** A font as the model reads it: can a value be drawn in it, and can printed text be changed in it. */
export interface FontFact {
  readonly ref: ObjRef;
  readonly baseFont: string;
  readonly subset: boolean;
  readonly embedded: boolean;
  readonly type: "Type1" | "TrueType" | "Type0" | "Type3" | "MMType1" | "standard14";
  /** From the embedded program's OS/2 table. */
  readonly fsType: number | null;
  readonly unicode: "to_unicode" | "standard_encoding" | "none";
}

export type SignatureKind = "approval" | "certification" | "doc_timestamp" | "usage_rights";
/** A signature and what it permits. The core says intact, never valid. */
export interface SignatureModel {
  readonly key: SigKey;
  readonly kind: SignatureKind;
  /** null for usage rights, which is not a field. */
  readonly field: string | null;
  /** /Name, else the certificate subject's common name; shown, never trusted. */
  readonly signer: string | null;
  readonly when: string | null;
  readonly reason: string | null;
  readonly subFilter: string;
  readonly byteRange: readonly [number, number, number, number];
  /** whole: the range ends at a revision's end, the end-of-line after its %%EOF included. */
  readonly covers: { readonly revision: number; readonly of: number; readonly whole: boolean };
  /** Through kernel/crypto's digest, SHA-256 and SHA-384 only: any other algorithm is not_checked. */
  readonly digest: "intact" | "broken" | "not_checked";
  /** A certification's P (ISO 32000-2 12.8.2.2). */
  readonly docMdp: 1 | 2 | 3 | null;
  /** FieldMDP. p: the PDF 2.0 permission, from the transform's /P or the field's /Lock /P. */
  readonly lock: {
    readonly action: "All" | "Include" | "Exclude";
    readonly fields: readonly string[];
    readonly p: 1 | 2 | 3 | null;
  } | null;
  /** UR3 /TransformParams. */
  readonly usage: {
    readonly form: readonly string[];
    readonly annots: readonly string[];
    readonly signature: readonly string[];
  } | null;
}

export type NoteKind =
  | "note"
  | "free_text"
  | "highlight"
  | "underline"
  | "strikeout"
  | "squiggly"
  | "ink"
  | "shape"
  | "stamp"
  | "file"
  | "link"
  | "redact"
  | "caret"
  | "other";
export interface CaretPoint {
  readonly before: string;
  readonly after: string;
}
/** A markup annotation as read; widgets and links are elsewhere. */
export interface NoteModel {
  readonly anchor: AnchorId;
  readonly ref: ObjRef;
  readonly page: PageKey;
  readonly kind: NoteKind;
  readonly author: string | null;
  readonly text: string | null;
  readonly modified: string | null;
  readonly rect: Rect;
  /** The page text under a markup's quads, or under a note's rectangle, read through PDFium's character boxes. */
  readonly on: { readonly quads: readonly Rect[]; readonly quoted: string } | null;
  readonly replyTo: AnchorId | null;
  /** /RT /Group: one change with the note /IRT names, whose text and author stand for both (ISO 32000-1 12.5.6.2). */
  readonly group: boolean;
  /** A caret's point (ISO 32000-1 12.5.6.11): the words just before and just after it on its line. */
  readonly point: CaretPoint | null;
  readonly hidden: boolean;
  /** A text box whose line points at what it speaks of (/CL, ISO 32000-1 12.5.6.6), given for one. */
  readonly callout?: true;
  readonly ours: boolean;
  /** /NM: a note pdf.annotate puts on a field names that field after "-on-" (notes/write.ts). */
  readonly nm: string | null;
  /**
   * The ink a note of ours is drawn in, read from its colour (notes/marked.ts, printed.ts): null for its kind's own
   * colour, a printed note in none of the inks, and for another's note.
   */
  readonly ink: NoteInk | null;
}
/** Where a link or a bookmark leads: a page and how far down it, an address, or what else it does. */
export type LinkTarget =
  | { readonly page: PageKey; readonly top: number | null }
  | { readonly url: string }
  | { readonly does: string };
export interface OutlineItem {
  readonly title: string;
  readonly open: boolean;
  readonly children: readonly OutlineItem[];
  /** null: it leads nowhere. */
  readonly target: LinkTarget | null;
}
export interface Attachment {
  readonly name: string;
  readonly bytes: number;
  readonly mime: string | null;
  readonly where: "document" | { readonly note: AnchorId };
}
export interface TagFacts {
  readonly elements: number;
  readonly lang: string | null;
  readonly widgetsTagged: number;
  readonly roleMap: boolean;
}
/**
 * Printed in every header. covered_text: glyph boxes under a later opaque fill or image. layer_off: a layer that is
 * switched off, with the characters its marks hold on each page, which are none of the page's, and the first of them.
 */
export type PdfHiddenFact =
  | { readonly fact: "hidden_field"; readonly field: AnchorId }
  | {
      readonly fact: "invisible_text" | "white_text" | "text_outside_crop" | "covered_text";
      readonly page: number;
      readonly chars: number;
    }
  | { readonly fact: "hidden_note"; readonly note: AnchorId }
  | {
      readonly fact: "script";
      readonly where: "open_action" | "document" | "field" | "page";
      readonly count: number;
    }
  | {
      readonly fact: "layer_off";
      readonly layer: string;
      readonly on: readonly { readonly page: number; readonly chars: number; readonly text: string }[];
    }
  | { readonly fact: "earlier_revisions"; readonly count: number };
/** Carried as bytes, never written. */
export interface KeptObject {
  readonly kind:
    | "javascript"
    | "optional_content"
    | "three_d"
    | "rich_media"
    | "piece_info"
    | "xfa_template"
    | "unknown_page_key";
  readonly ref: ObjRef;
  readonly description: string;
}
/** A proposed redaction, review state in the session and never file bytes. */
export interface RedactionMark {
  readonly anchor: AnchorId;
  readonly target: MarkTarget;
  readonly boxes: readonly { readonly page: PageKey; readonly rect: Rect }[];
  readonly reason: string | null;
  readonly propagatedFrom: AnchorId | null;
  readonly review: "proposed" | "approved" | "rejected";
}

export const SignatureKindSchema: Schema<SignatureKind> = z.enum([
  "approval",
  "certification",
  "doc_timestamp",
  "usage_rights",
]);
export const NoteKindSchema: Schema<NoteKind> = z.enum([
  "note",
  "free_text",
  "highlight",
  "underline",
  "strikeout",
  "squiggly",
  "ink",
  "shape",
  "stamp",
  "file",
  "link",
  "redact",
  "caret",
  "other",
]);
const count = z.number().int().min(1);
export const PdfHiddenFactSchema: Schema<PdfHiddenFact> = z.union([
  z.strictObject({ fact: z.literal("hidden_field"), field: AnchorIdSchema }),
  z.strictObject({
    fact: z.enum(["invisible_text", "white_text", "text_outside_crop", "covered_text"]),
    page: count,
    chars: count,
  }),
  z.strictObject({ fact: z.literal("hidden_note"), note: AnchorIdSchema }),
  z.strictObject({
    fact: z.literal("script"),
    where: z.enum(["open_action", "document", "field", "page"]),
    count,
  }),
  z.strictObject({
    fact: z.literal("layer_off"),
    layer: z.string(),
    on: z.array(z.strictObject({ page: count, chars: count, text: z.string() })),
  }),
  z.strictObject({ fact: z.literal("earlier_revisions"), count }),
]);
export const PdfOpenRefusalSchema: Schema<PdfOpenRefusal> = z.union([
  z.strictObject({
    reason: z.literal("encrypted"),
    case: z.enum(["user_password", "rc4", "revision", "handler", "damaged"]),
    handler: z.string(),
    revision: z.number().int(),
    permissions: z.number().int(),
  }),
  z.strictObject({
    reason: z.enum(["not_pdf", "malformed", "too_large", "engine_deadline"]),
    detail: z.string(),
  }),
]);
export const RedactionMarkSchema: Schema<RedactionMark> = z.strictObject({
  anchor: AnchorIdSchema,
  target: MarkTargetSchema,
  boxes: z.array(z.strictObject({ page: PageKeySchema, rect: RectSchema })),
  reason: z.nullable(z.string()),
  propagatedFrom: z.nullable(AnchorIdSchema),
  review: z.enum(["proposed", "approved", "rejected"]),
});
