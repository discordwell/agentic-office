// A Word file's bytes opened, or why they are not, and the facts of the file.
import { randomBytes } from "node:crypto";
import type { OpenDocument, PackageRefusal } from "@agentic-office/contracts";
import type { FileId } from "@agentic-office/files";
import { newId, type Entropy } from "@agentic-office/ids";
import { tracksChanges } from "@agentic-office/service/ao";
import {
  DEFAULT_LIMITS,
  documentLanguages,
  mainDocumentPart,
  namedPart,
  openPackage,
  packageParts,
  protectionOf,
  relationshipsOf,
  sectionProps,
  setupOf,
} from "@agentic-office/service/core";
import type { Layout } from "./layout.ts";
import { openFile, type OpenFile } from "./open.ts";
import type { Refusal, Section, WordFacts } from "./types.ts";

export const ENTROPY: Entropy = { bytes: (n) => new Uint8Array(randomBytes(n)) };

const SIGNED = /\/digital-signature\/origin$/u;
const OTHER_FORMATS: ReadonlySet<PackageRefusal["reason"]> = new Set([
  "unsupported_main_part",
  "binary_workbook",
  "binary_presentation",
]);
const isZip = (bytes: Uint8Array): boolean => bytes[0] === 0x50 && bytes[1] === 0x4b;

/** A Word file held open. */
export interface WordFile {
  readonly open: OpenFile;
  /** What the sessions over it call it. */
  readonly id: FileId;
  readonly doc: OpenDocument;
}
export type Opened =
  | { readonly ok: true; readonly file: WordFile }
  | { readonly ok: false; readonly refused: Refusal };

export function openedFile(bytes: Uint8Array): Opened {
  const open = openFile(bytes);
  return open.held("word file", () => openedAnew(open));
}

const wordFile = (open: OpenFile, doc: OpenDocument): WordFile => {
  for (const p of packageParts(doc)) open.weight += p.xml?.text.length ?? 0;
  return { open, id: newId<"file">({ now: () => new Date(0) }, ENTROPY), doc };
};

/** Holds a file that a call wrote open, as the document it was written from. */
export function holdFile(bytes: Uint8Array, doc: OpenDocument): OpenFile {
  const open = openFile(bytes);
  open.held("word file", (): Opened => ({ ok: true, file: wordFile(open, doc) }));
  return open;
}

function openedAnew(open: OpenFile): Opened {
  const { bytes } = open;
  const read = openPackage(bytes, DEFAULT_LIMITS);
  if (read.ok) return { ok: true, file: wordFile(open, read.doc) };
  const { reason, detail } = read.refusal;
  const refused = (code: string, said: string): Opened => ({ ok: false, refused: { edit: null, code, said } });
  if (reason === "encrypted") return refused("encrypted", "The file is encrypted: only its password opens it.");
  if (OTHER_FORMATS.has(reason) || !isZip(bytes))
    return refused("format_not_served", "This is no Word file (.docx), no workbook (.xlsx) and no deck (.pptx), the formats read and changed here.");
  return refused("file_unreadable", `The file does not read: ${detail}.`);
}

export const isSigned = (doc: OpenDocument): boolean => relationshipsOf(doc, null).some((r) => SIGNED.test(r.type));

const points = (twips: number): number => twips / 20;

/** Each section's pages. The line that ends one shows the break its paragraph holds. */
function sectionsOf({ doc, lines }: Layout): Section[] {
  const n = namedPart(doc, mainDocumentPart(doc));
  if (n === null) return [];
  const breaks = new Map(lines.flatMap((l) => (l.kind === "section_mark" && l.scope === "body" ? [[l.el, l.line] as const] : [])));
  return sectionProps(n).map((sect): Section => {
    const { width, height, margins: m, columns, start } = setupOf(n, sect);
    let para = n.t.parent[sect] ?? -1;
    while (para >= 0 && n.name[para] !== "w:p") para = n.t.parent[para] ?? -1;
    return {
      line: breaks.get(para) ?? null,
      start,
      width: points(width),
      height: points(height),
      margins: { top: points(m.top), right: points(m.right), bottom: points(m.bottom), left: points(m.left) },
      columns,
    };
  });
}

export function factsOf(layout: Layout): WordFacts {
  const { doc } = layout;
  const lock = protectionOf(doc);
  return {
    tracks: tracksChanges(doc),
    locked: lock === null ? null : { to: lock.kind, open: lock.open, password: lock.password },
    signed: isSigned(doc),
    language: documentLanguages(doc)?.val || null,
    sections: sectionsOf(layout),
  };
}
