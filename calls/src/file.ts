// A Word file's bytes opened, or why they are not, and the facts of the file.
import type { OpenDocument, PackageRefusal } from "@agentic-office/contracts";
import { tracksChanges } from "@agentic-office/service/ao";
import {
  DEFAULT_LIMITS,
  documentLanguages,
  mainDocumentPart,
  namedPart,
  openPackage,
  protectionOf,
  relationshipsOf,
  sectionProps,
  setupOf,
  viewOf,
} from "@agentic-office/service/core";
import type { Layout } from "./layout.ts";
import type { Facts, Head, Refusal, Section } from "./types.ts";

const SIGNED = /\/digital-signature\/origin$/u;
const OTHER_FORMATS: ReadonlySet<PackageRefusal["reason"]> = new Set([
  "unsupported_main_part",
  "binary_workbook",
  "binary_presentation",
]);
const isZip = (bytes: Uint8Array): boolean => bytes[0] === 0x50 && bytes[1] === 0x4b;

export type Opened =
  | { readonly ok: true; readonly doc: OpenDocument }
  | { readonly ok: false; readonly refused: Refusal };

export function openedFile(bytes: Uint8Array): Opened {
  const read = openPackage(bytes, DEFAULT_LIMITS);
  if (read.ok) return read;
  const { reason, detail } = read.refusal;
  const refused = (code: string, said: string): Opened => ({ ok: false, refused: { edit: null, code, said } });
  if (reason === "encrypted") return refused("encrypted", "The file is encrypted: only its password opens it.");
  if (OTHER_FORMATS.has(reason) || !isZip(bytes))
    return refused("format_not_served", "This is no Word file (.docx), the one format read and changed here.");
  return refused("file_unreadable", `The file does not read as a Word file: ${detail}.`);
}

export const isSigned = (doc: OpenDocument): boolean => relationshipsOf(doc, null).some((r) => SIGNED.test(r.type));

const points = (twips: number): number => twips / 20;

/** The headers and footers each section shows, by its place from 1. */
function headsOf({ doc, lines }: Layout): Map<number, Head[]> {
  const out = new Map<number, Head[]>();
  for (const s of viewOf(doc).stories)
    for (const { section, pages, linked } of s.shows ?? []) {
      const head: Head = {
        head: s.scope.startsWith("hdr") ? "header" : "footer",
        pages: pages === "first" || pages === "even" ? pages : "all",
        lines: lines.flatMap((l) => (l.scope === s.scope ? [l.line] : [])),
        own: !linked,
      };
      out.set(section, [...(out.get(section) ?? []), head]);
    }
  return out;
}

/** Each section's pages. The line that ends one shows the break its paragraph holds. */
export function sectionsOf(layout: Layout): Section[] {
  const { doc, lines } = layout;
  const n = namedPart(doc, mainDocumentPart(doc));
  if (n === null) return [];
  const breaks = new Map(lines.flatMap((l) => (l.kind === "section_mark" && l.scope === "body" ? [[l.el, l.line] as const] : [])));
  const heads = headsOf(layout);
  return sectionProps(n).map((sect, k): Section => {
    const { width, height, margins: m, columns, start, numbersFrom } = setupOf(n, sect);
    let para = n.t.parent[sect] ?? -1;
    while (para >= 0 && n.name[para] !== "w:p") para = n.t.parent[para] ?? -1;
    return {
      line: breaks.get(para) ?? null,
      start,
      width: points(width),
      height: points(height),
      margins: { top: points(m.top), right: points(m.right), bottom: points(m.bottom), left: points(m.left) },
      columns,
      numbersFrom,
      heads: heads.get(k + 1) ?? [],
    };
  });
}

export function factsOf(layout: Layout): Facts {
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
