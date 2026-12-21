// The object layer's seam: what the rest of core/pdf reads and writes, as PdfValue. Only this directory imports
// @cantoo/pdf-lib.
import type { ChangeWhy, PdfEncryption } from "@agentic-office/contracts";
import type { ObjRef } from "@agentic-office/types";
import type { Placed } from "./append.ts";
import type { RevisionSpan } from "./revisions.ts";
import type { PdfValue } from "./value.ts";
import type { XrefForm } from "./xref.ts";

/**
 * One object an update writes. A changed object keeps its number and generation. The k-th change whose ref is "new"
 * (from 0, in the order given) takes number /Size + k and generation 0, so a value may name it with newRef(doc, k).
 * `why` says which keys may differ from the base (ALLOWED_KEYS in checks.ts).
 */
export interface ObjectChange {
  readonly ref: ObjRef | "new";
  readonly value: PdfValue;
  readonly why: ChangeWhy;
}

export interface XrefFacts {
  /** The form of the newest section, which an appended section takes. */
  readonly last: XrefForm;
  /** True when the chain could not be walked as written. */
  readonly repaired: boolean;
  /** True only when the linearization dictionary's /L equals the file's length. */
  readonly linearized: boolean;
  /** The file's last startxref: an appended section's /Prev. */
  readonly startxref: number;
  /** The newest trailer's /Size, or one past the largest object number in use. */
  readonly size: number;
  readonly problems: readonly string[];
}

export interface ObjectDoc {
  /** The file as stored: what a signature's byte range covers and what an update appends to. */
  readonly bytes: Uint8Array;
  /**
   * What PDFium, PDF.js and pdf-lib read: `bytes`, or for an encrypted file its plain twin, the same objects under the
   * same numbers with strings and streams opened and no /Encrypt. No engine is handed an encrypted file.
   */
  readonly plain: Uint8Array;
  /** The standard handler that opened the file and what its /P permits; null for a file that is not encrypted. */
  readonly encryption: PdfEncryption | null;
  /** An object's value as an encrypted file stores it, under the file's key; null for a file that is not encrypted. */
  readonly sealed: ((p: Placed) => PdfValue) | null;
  /** The newest trailer, with /Root, /Info and /ID from an older one where it lacks them. */
  readonly trailer: PdfValue;
  /** By the /Prev chain, a hybrid table's /XRefStm followed, in file order. */
  readonly revisions: readonly RevisionSpan[];
  readonly xref: XrefFacts;
  /** Every object in use. */
  refs(): readonly ObjRef[];
  get(ref: ObjRef): PdfValue | null;
  /** The index in `revisions` of the revision whose section lists the object's current entry, or -1. */
  revisionOf(ref: ObjRef): number;
  /** A stream's data as stored, opened in an encrypted file. */
  raw(ref: ObjRef): Uint8Array;
  decoded(ref: ObjRef): Uint8Array | { readonly refused: "filter"; readonly filter: string };
  /**
   * These bytes followed by one update that holds only `changes`, after the last %%EOF. In an encrypted file the
   * changes' strings and streams are sealed with the file's key, and the trailer keeps /Encrypt and /ID.
   */
  /** `fresh`: numbers above the base's size a change may name, kept as given (notes/history.ts's folded update). */
  append(
    changes: readonly ObjectChange[],
    fresh?: ReadonlySet<number>,
  ): {
    readonly bytes: Uint8Array;
    readonly added: readonly ObjRef[];
  };
  /**
   * A whole new file of `keep` and `changes`, with one cross-reference table and no earlier revisions. An encrypted
   * file's objects are sealed with its key, as an update's are, and its trailer keeps /Encrypt and /ID.
   */
  rewrite(keep: ReadonlySet<ObjRef>, changes: readonly ObjectChange[]): Uint8Array;
}
