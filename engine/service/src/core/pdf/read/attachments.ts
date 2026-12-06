// Attachments: the document's embedded files and those of file-attachment notes, each with its name, size and media
// type as stored. They are listed, not opened.
import type { Attachment, NoteModel } from "@agentic-office/contracts";
import { dictOf, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import type { AnnotRef } from "./notes.ts";
import { at, catalogOf, nameAt, nameTree, numAt, resolve, textAt } from "./values.ts";

/** A file specification's attachment: its /UF or /F name, /Params /Size or the decoded length, and /Subtype. */
function fromSpec(
  doc: ObjectDoc,
  spec: PdfValue | null,
  key: string,
): Omit<Attachment, "where"> | null {
  const ef = dictOf(at(doc, spec, "EF"));
  const raw = ef?.get("UF") ?? ef?.get("F");
  const file = resolve(doc, raw);
  if (file === null) return null;
  const size = numAt(doc, at(doc, file, "Params"), "Size");
  const decoded = size === null && raw?.t === "ref" ? doc.decoded(raw.v) : null;
  return {
    name: textAt(doc, spec, "UF") ?? textAt(doc, spec, "F") ?? key,
    bytes: size ?? (decoded instanceof Uint8Array ? decoded.length : 0),
    mime: nameAt(doc, file, "Subtype"),
  };
}

export function readAttachments(
  doc: ObjectDoc,
  annots: readonly AnnotRef[],
  notes: readonly NoteModel[],
): Attachment[] {
  const tree = nameTree(doc, at(doc, at(doc, catalogOf(doc), "Names"), "EmbeddedFiles"));
  const documentFiles = tree.flatMap(({ key, value }): Attachment[] => {
    const a = fromSpec(doc, value, key);
    return a === null ? [] : [{ ...a, where: "document" }];
  });
  const byRef = new Map(notes.map((n) => [n.ref, n.anchor]));
  const noteFiles = annots.flatMap((n): Attachment[] => {
    const anchor = byRef.get(n.ref);
    if (n.subtype !== "FileAttachment" || anchor === undefined) return [];
    const a = fromSpec(doc, at(doc, { t: "ref", v: n.ref }, "FS"), "attachment");
    return a === null ? [] : [{ ...a, where: { note: anchor } }];
  });
  return [...documentFiles, ...noteFiles];
}
