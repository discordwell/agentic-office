// A Word file's bytes opened, or why they are not, and the facts of the file.
import { randomBytes } from "node:crypto";
import type { OpenDocument, PackageRefusal } from "@agentic-office/contracts";
import { inTurns } from "@agentic-office/contracts/turns";
import type { FileId } from "@agentic-office/files";
import { newId, type Entropy } from "@agentic-office/ids";
import { tracksChanges } from "@agentic-office/service/ao";
import {
  DEFAULT_LIMITS,
  documentLanguages,
  evenAndOddPages,
  firstPageSections,
  mainDocumentPart,
  namedPart,
  openSteps,
  ownSteps,
  packageParts,
  protectionOf,
  related,
  relationshipsOf,
  sectionProps,
  setupOf,
  viewOf,
  viewSteps,
} from "@agentic-office/service/core";
import type { Layout } from "./layout.ts";
import { holdsMacros, isSigned } from "./kept.ts";
import { stylesOf } from "./objects/styles.ts";
import { openFile, type OpenFile } from "./open.ts";
import { openPlaces } from "./places.ts";
import { repeatsOf } from "./repeats.ts";
import type { Head, HeadPages, Refusal, Section, WordFacts } from "./types.ts";

export const ENTROPY: Entropy = { bytes: (n) => new Uint8Array(randomBytes(n)) };

const OTHER_FORMATS: ReadonlySet<PackageRefusal["reason"]> = new Set([
  "unsupported_main_part",
  "binary_workbook",
  "binary_presentation",
]);
const isZip = (bytes: Uint8Array): boolean => bytes[0] === 0x50 && bytes[1] === 0x4b;

/** So many bytes a file held open takes for each character of its XML, with its lines and what else is made of it. */
const HELD = 8;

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

export async function openedFile(bytes: Uint8Array): Promise<Opened> {
  const open = openFile(bytes);
  return open.held("word file", () => openedAnew(open));
}

const wordFile = (open: OpenFile, doc: OpenDocument): WordFile => {
  for (const p of packageParts(doc)) open.weight += HELD * (p.xml?.text.length ?? 0);
  return { open, id: newId<"file">({ now: () => new Date(0) }, ENTROPY), doc };
};

/** A file that a call wrote, held open; `doc`: the document it was written from, every part of which it has as it was read. */
export async function writtenFile(bytes: Uint8Array, doc: OpenDocument): Promise<Opened> {
  const open = openFile(bytes);
  return open.held("word file", () => openedAnew(open, doc));
}

async function openedAnew(open: OpenFile, from?: OpenDocument): Promise<Opened> {
  const { bytes } = open;
  const read = await inTurns(from === undefined ? openSteps(bytes, DEFAULT_LIMITS) : ownSteps(from, DEFAULT_LIMITS));
  if (read.ok) {
    await inTurns(viewSteps(read.doc));
    return { ok: true, file: wordFile(open, read.doc) };
  }
  const { reason, detail } = read.refusal;
  const refused = (code: string, said: string): Opened => ({ ok: false, refused: { edit: null, code, said } });
  if (reason === "encrypted") return refused("encrypted", "The file is encrypted: only its password opens it.");
  if (reason === "binary_presentation")
    return refused("format_not_served", "This is a deck of the old form (.ppt), which is not read here: saved as a .pptx, it is.");
  if (OTHER_FORMATS.has(reason) || !isZip(bytes))
    return refused("format_not_served", "This is no Word file (.docx).");
  return refused("file_unreadable", `The file does not read: ${detail}.`);
}

const points = (twips: number): number => twips / 20;

/** The headers and footers each section shows, by its place from 1. */
function headsOf({ doc, lines }: Layout): Map<number, Head[]> {
  const out = new Map<number, Head[]>();
  const { stories } = viewOf(doc);
  const byScope = Map.groupBy(lines, (l) => l.scope);
  for (const s of stories)
    for (const { section, pages, linked } of s.shows ?? []) {
      const head: Head = {
        head: s.scope.startsWith("hdr") ? "header" : "footer",
        pages: pages === "first" || pages === "even" ? pages : "all",
        lines: (byScope.get(s.scope) ?? []).map((l) => l.line),
        own: !linked,
      };
      out.set(section, [...(out.get(section) ?? []), head]);
    }
  // A first or even page that is apart and has none is blank where the others have one.
  const main = mainDocumentPart(doc);
  const n = namedPart(doc, main);
  const even = evenAndOddPages(namedPart(doc, related(relationshipsOf(doc, main), "settings")));
  const first = new Set(n === null ? [] : firstPageSections(n));
  for (const [section, heads] of out)
    for (const head of ["header", "footer"] as const)
      for (const pages of ["first", "even"] as const) {
        const has = (of: HeadPages): boolean => heads.some((h) => h.head === head && h.pages === of);
        if ((pages === "first" ? first.has(section) : even) && has("all") && !has(pages)) heads.push({ head, pages, lines: [], own: false });
      }
  return out;
}

const SECTIONS = new WeakMap<Layout, readonly Section[]>();
/** Each section's pages. The line that ends one shows the break its paragraph holds. */
export function sectionsOf(layout: Layout): readonly Section[] {
  const sections = SECTIONS.get(layout) ?? sectionsIn(layout);
  SECTIONS.set(layout, sections);
  return sections;
}

function sectionsIn(layout: Layout): Section[] {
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

export function factsOf(layout: Layout): WordFacts {
  const { doc } = layout;
  const lock = protectionOf(doc);
  return {
    tracks: tracksChanges(doc),
    locked: lock === null ? null : { to: lock.kind, open: lock.open, password: lock.password },
    signed: isSigned(doc),
    macros: holdsMacros(doc),
    language: documentLanguages(doc)?.val || null,
    sections: structuredClone(sectionsOf(layout)) as Section[],
    styles: stylesOf(layout),
    repeats: repeatsOf(layout),
    places: openPlaces(layout),
  };
}
