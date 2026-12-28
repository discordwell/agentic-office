// Whether a Word file tracks changes: Track Changes is on in its settings. Then ao's edits are tracked; otherwise they
// are written directly, unless --track asks. Pending changes alone do not turn tracking on: Word does not track typing
// in such a file.
import type { OpenDocument } from "@agentic-office/contracts";
import {
  changeCount,
  DEFAULT_LIMITS,
  hasFormFields,
  mainDocumentPart,
  openPackage,
  packageParts,
  partXml,
  protectionOf,
  readDocument,
} from "../core/index.ts";
import { decodeText } from "../core/xml/index.ts";
import { OPEN_FORM, protectionSaid } from "../folder/docx/render/protection.ts";

const SETTINGS = "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml";
/** w:trackRevisions with no w:val, or a true one. */
const TRACKING = /<w:trackRevisions\b(?![^>]*w:val="(?:false|0|off)")/u;
/** A tracked insertion, deletion, move or format change. */
const REVISION = /<w:(?:ins|del|moveFrom|moveTo|rPrChange|pPrChange)\b/u;

/** A Word part's text under Office's own prefixes, whatever the program that wrote it calls them. */
function textOf(doc: OpenDocument, name: string): string {
  const read = partXml(doc, name);
  return read?.ok === true ? read.xml.text : "";
}

/** True when the file's Track Changes setting is on, or its owner's protection has every edit tracked. */
export function tracksChanges(doc: OpenDocument): boolean {
  const settings = packageParts(doc).find((part) => part.contentType === SETTINGS);
  if (settings !== undefined && TRACKING.test(textOf(doc, settings.name))) return true;
  return protectionOf(doc)?.kind === "trackedChanges";
}

/** As tracksChanges, of a file's bytes; false for a file the package reader refuses. */
export function fileTracks(bytes: Uint8Array): boolean {
  const opened = openPackage(bytes, DEFAULT_LIMITS);
  return opened.ok && tracksChanges(opened.doc);
}

/** True when the file's body holds a tracked change; false for a file the package reader refuses. */
export function holdsRevisions(bytes: Uint8Array): boolean {
  const opened = openPackage(bytes, DEFAULT_LIMITS);
  return opened.ok && REVISION.test(textOf(opened.doc, mainDocumentPart(opened.doc)));
}

const INSERTED = /<w:ins\b[^>]*(?<!\/)>([^]*?)<\/w:ins>/gu;
const WORDS = /<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/gu;

/** How often a file holds a tracked insertion of just these words. */
export function insertionsOf(bytes: Uint8Array): (words: string) => number {
  const opened = openPackage(bytes, DEFAULT_LIMITS);
  const parts = opened.ok ? packageParts(opened.doc).filter((p) => p.contentType?.includes("wordprocessingml") === true).map((p) => textOf(opened.doc, p.name)) : [];
  const all = Map.groupBy(parts.flatMap((t) => [...t.matchAll(INSERTED)].map((m) => decodeText([...(m[1] ?? "").matchAll(WORDS)].map((w) => w[1] ?? "").join("")))), (words) => words);
  return (words) => all.get(words)?.length ?? 0;
}

/** A file's tracked changes, by kind, and its comments and their replies. */
export interface ReviewCount {
  readonly insertions: number;
  readonly deletions: number;
  readonly moves: number;
  /** Tracked format changes: of runs, of paragraphs, of tables, rows and cells, and of sections. */
  readonly formats: number;
  /** The tracked changes of each author, "" for those that name none. */
  readonly authors: ReadonlyMap<string, number>;
  /** The authors with an insertion among them. */
  readonly typists: ReadonlySet<string>;
  /** Comments that start a thread, and the replies to them, as the folder's guide counts them. */
  readonly comments: number;
  readonly replies: number;
}

/** The saved file's tracked changes and comments, as a reviewer counts them; null for a file the reader refuses. */
export function reviewCount(bytes: Uint8Array): ReviewCount | null {
  const opened = openPackage(bytes, DEFAULT_LIMITS);
  if (!opened.ok) return null;
  const { kinds, authors, typists } = changeCount(opened.doc);
  const all = [...readDocument(opened.doc).comments.values()];
  const comments = all.filter((c) => c.replyTo === null).length;
  return {
    insertions: kinds.ins,
    deletions: kinds.del,
    moves: kinds.move,
    formats: kinds.format,
    authors,
    typists,
    comments,
    replies: all.length - comments,
  };
}

/**
 * What the save that writes an author's first tracked changes says of a file whose Track Changes setting is off: ao
 * leaves the setting as it is, so a person's own typing beside those changes is not tracked.
 */
export function trackingSaid(was: Uint8Array, now: Uint8Array, author: string): string[] {
  const held = (bytes: Uint8Array): number => reviewCount(bytes)?.authors.get(author) ?? 0;
  return fileTracks(now) || held(was) > 0 || held(now) === 0
    ? []
    : [
        "The file's own Track Changes setting is off, as it was: what a person types in it in Word is not tracked until they turn it on (Review, Track Changes).",
      ];
}

/** What a save says of a file its owner protects with Word's Restrict Editing, or that it made a form; else nothing. */
export function protectedSaid(was: Uint8Array, now: Uint8Array): string[] {
  const opened = openPackage(now, DEFAULT_LIMITS);
  if (!opened.ok) return [];
  const p = protectionOf(opened.doc);
  if (p === null && !hasFormFields(opened.doc)) return [];
  const before = openPackage(was, DEFAULT_LIMITS);
  if (p === null) return before.ok && !hasFormFields(before.doc) ? [OPEN_FORM] : [];
  return [
    protectionSaid(p, before.ok ? protectionOf(before.doc) : null, hasFormFields(opened.doc)),
  ];
}
