// Whether a Word file tracks changes: Track Changes is on in its settings. Then ao's edits are tracked; otherwise they
// are written directly, unless --track asks. Pending changes alone do not turn tracking on: Word does not track typing
// in such a file.
import type { OpenDocument } from "@agentic-office/contracts";
import {
  DEFAULT_LIMITS,
  mainDocumentPart,
  openPackage,
  packageParts,
  partBytes,
  readDocument,
} from "../core/index.ts";

const SETTINGS = "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml";
/** w:trackRevisions with no w:val, or a true one. */
const TRACKING = /<w:trackRevisions\b(?![^>]*w:val="(?:false|0|off)")/u;
/** A tracked insertion, deletion, move or format change. */
const REVISION = /<w:(?:ins|del|moveFrom|moveTo|rPrChange|pPrChange)\b/u;

function textOf(doc: OpenDocument, name: string): string {
  const read = partBytes(doc, name);
  return read?.ok === true ? new TextDecoder().decode(read.bytes) : "";
}

/** True when the file's Track Changes setting is on; false for a file the package reader refuses. */
export function fileTracks(bytes: Uint8Array): boolean {
  const opened = openPackage(bytes, DEFAULT_LIMITS);
  if (!opened.ok) return false;
  const settings = packageParts(opened.doc).find((part) => part.contentType === SETTINGS);
  return settings !== undefined && TRACKING.test(textOf(opened.doc, settings.name));
}

/** True when the file's body holds a tracked change; false for a file the package reader refuses. */
export function holdsRevisions(bytes: Uint8Array): boolean {
  const opened = openPackage(bytes, DEFAULT_LIMITS);
  return opened.ok && REVISION.test(textOf(opened.doc, mainDocumentPart(opened.doc)));
}

/** A file's tracked changes, by kind, and its comments and their replies. */
export interface ReviewCount {
  readonly insertions: number;
  readonly deletions: number;
  readonly moves: number;
  /** Tracked format changes: of runs, of paragraphs, of tables, rows and cells, and of sections. */
  readonly formats: number;
  /** Comments that start a thread, and the replies to them, as the folder's guide counts them. */
  readonly comments: number;
  readonly replies: number;
}

/** The parts whose paragraphs hold tracked changes a reviewer goes through: the body, notes, headers and footers. */
const STORY = /wordprocessingml\.(?:document\.main|footnotes|endnotes|header|footer)\+xml$/u;
const PARA = /<w:p(?:\s[^>]*[^/])?>[\s\S]*?<\/w:p>/gu;
/**
 * A revision's start or end, a whole run, a whole math run, or an equation's start; a revision that marks a
 * paragraph's or a row's mark closes itself, and runs do not nest.
 */
const MARK =
  /<w:(ins|del|moveFrom|moveTo)\b([^>]*?)(\/?)>|<\/w:(?:ins|del|moveFrom|moveTo)>|<w:r(?:\s[^>]*)?>[\s\S]*?<\/w:r>|<m:r(?:\s[^>]*)?>[\s\S]*?<\/m:r>|<m:oMath(?:Para)?\b[^>]*>/gu;
/**
 * What a reviewer reads as changed: a run's or a math run's words, a picture, an embedded object, a symbol, or an
 * equation whole. A comment's or a note's reference holds none of these, and is no change a reviewer reads.
 */
const SHOWS = /^<m:oMath|<(?:w:(?:t|delText|drawing|pict|object|sym)|m:t)\b/u;

/** A run's tracked format change, its author and date in its attributes. */
const RUN_FORMAT = /<w:rPrChange\b([^>]*)>/u;
/** A paragraph's, its mark's, a table's, a row's, a cell's or a section's tracked format change. */
const OTHER_FORMAT = /<w:(?:pPrChange|tblPrChange|tblGridChange|trPrChange|tcPrChange|sectPrChange)\b/gu;
const MARK_FORMAT = /<w:pPr\b[^>]*>(?:(?!<\/w:pPr>)[\s\S])*?<w:rPrChange\b/u;
const keyOf = (head: string, attrs: string): string =>
  `${head} ${attrs}`.replace(/\s*w:id="[^"]*"/u, "");

/**
 * Counted as a reviewer reads them: in each paragraph, the runs of words, objects and equations one after another
 * under revisions of one kind, author and date are one change, and the next one under another starts the next; so
 * too runs one after another whose format one author changed at one time. Each paragraph's, its mark's, table's,
 * row's, cell's and section's format change is one.
 */
function changesIn(xml: string, out: Record<"ins" | "del" | "move" | "format", number>): void {
  out.format += (xml.match(OTHER_FORMAT) ?? []).length;
  for (const p of xml.match(PARA) ?? []) {
    if (MARK_FORMAT.test(p)) out.format += 1;
    const open: { kind: string; key: string }[] = [];
    let last: string | null = null;
    let lastFormat: string | null = null;
    for (const m of p.matchAll(MARK)) {
      if (m[1] !== undefined && m[3] === "/") continue;
      if (m[1] !== undefined) {
        open.push({ kind: m[1], key: keyOf(m[1], m[2] ?? "") });
        continue;
      }
      if (m[0].startsWith("</")) {
        open.pop();
        continue;
      }
      if (!SHOWS.test(m[0])) continue;
      const format = RUN_FORMAT.exec(m[0]);
      const formatKey = format === null ? null : keyOf("format", format[1] ?? "");
      if (formatKey !== null && formatKey !== lastFormat) out.format += 1;
      lastFormat = formatKey;
      const top = open.at(-1);
      if (top !== undefined && top.key !== last) {
        const kind = top.kind === "ins" ? "ins" : top.kind === "del" ? "del" : "move";
        out[kind] += 1;
      }
      last = top?.key ?? null;
    }
  }
}

/** The saved file's tracked changes and comments, as a reviewer counts them; null for a file the reader refuses. */
export function reviewCount(bytes: Uint8Array): ReviewCount | null {
  const opened = openPackage(bytes, DEFAULT_LIMITS);
  if (!opened.ok) return null;
  const out = { ins: 0, del: 0, move: 0, format: 0 };
  for (const part of packageParts(opened.doc)) {
    const type = part.contentType ?? "";
    if (STORY.test(type)) changesIn(textOf(opened.doc, part.name), out);
  }
  const all = [...readDocument(opened.doc).comments.values()];
  const comments = all.filter((c) => c.replyTo === null).length;
  return {
    insertions: out.ins,
    deletions: out.del,
    moves: out.move,
    formats: out.format,
    comments,
    replies: all.length - comments,
  };
}
