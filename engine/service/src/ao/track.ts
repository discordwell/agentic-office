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
