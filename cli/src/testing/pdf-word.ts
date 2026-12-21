// What a Word file made from a PDF holds against the PDF and against the Word file the PDF was drawn from, as a later
// slice measures it again: the share of the PDF's words the Word body holds in their order, both ways; the text
// boxes, frames and line breaks in its body (none is the aim); its paragraphs, headings by level and list paragraphs
// by level, beside the source's. scripts/pdf-word-measure.ts prints these for files on disk.
import { readFileSync } from "node:fs";
import { DEFAULT_LIMITS, mainDocumentPart, openPackage, partXml } from "@agentic-office/service/core";

export interface WordParagraph {
  /** The paragraph's style id, as "Heading1"; null for Normal. */
  readonly style: string | null;
  /** Its list level from 0, or null when it is no list paragraph. */
  readonly level: number | null;
  readonly text: string;
}

export interface WordFacts {
  readonly paragraphs: readonly WordParagraph[];
  readonly textBoxes: number;
  readonly frames: number;
  /** Line breaks (w:br with no type, or a text-wrapping one, and w:cr) inside body paragraphs. */
  readonly breaks: number;
}

const ENTITIES: Readonly<Record<string, string>> = { lt: "<", gt: ">", quot: '"', apos: "'", amp: "&" };
const unescaped = (s: string): string => s.replace(/&(lt|gt|quot|apos|amp);/gu, (_, e: string) => ENTITIES[e] ?? "");

/** A Word file's main part read as its body paragraphs, with the text boxes, frames and breaks it holds. */
export function wordFacts(bytes: Uint8Array): WordFacts {
  const opened = openPackage(bytes, DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const read = partXml(opened.doc, mainDocumentPart(opened.doc));
  const xml = read?.ok === true ? read.xml.text : "";
  // A table's row counts as one paragraph, its cells' words apart by tabs, as a row made from a PDF is written.
  const rows = xml.replace(/<w:tr[ >][\s\S]*?<\/w:tr>/gu, (tr) => {
    const cells = [...tr.matchAll(/<w:tc[ >][\s\S]*?<\/w:tc>/gu)].map(([tc]) =>
      [...tc.matchAll(/<w:t(?: [^>]*)?>[^<]*<\/w:t>/gu)].map((t) => t[0]).join(""),
    );
    return `<w:p>${cells.join("<w:tab/>")}</w:p>`;
  });
  const paragraphs = [...rows.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].flatMap(([p]): WordParagraph[] => {
    const text = [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>|<w:tab\/>/gu)]
      .map((t) => (t[0] === "<w:tab/>" ? "\t" : unescaped(t[1] ?? "")))
      .join("");
    if (text.trim() === "") return [];
    const level = /<w:numPr>[\s\S]*?<w:ilvl w:val="(\d+)"\/>/u.exec(p)?.[1];
    const listed = /<w:numId w:val="[1-9]\d*"\/>/u.test(p);
    return [
      {
        style: /<w:pStyle w:val="([^"]+)"\/>/u.exec(p)?.[1] ?? null,
        level: listed ? Number(level ?? 0) : null,
        text,
      },
    ];
  });
  return {
    paragraphs,
    textBoxes: (xml.match(/<w:txbxContent[ >]/gu) ?? []).length,
    frames: (xml.match(/<w:framePr[ />]/gu) ?? []).length,
    breaks: (xml.match(/<w:br\/>|<w:br w:type="textWrapping"\/>|<w:cr\/>/gu) ?? []).length,
  };
}

export const wordFactsOf = (file: string): WordFacts => wordFacts(new Uint8Array(readFileSync(file)));

/** Words as compared: quotes and dashes made plain, a list's printed marker left out, as Word numbers its items. */
export function wordsOf(text: string): string[] {
  return text
    .replace(/[’‘]/gu, "'")
    .replace(/[“”]/gu, '"')
    .replace(/\u00ad/gu, "")
    .split(/\s+/u)
    .filter((w) => w !== "" && !/^(?:[•◦▪‣●○■□\-–—*o§]|\(?[0-9a-zA-Z]{1,3}[.)])$/u.test(w));
}

/** A body.md text's words as a reader sees them: its tags, markers, bold marks, line breaks and cell bars left out. */
export function typedWords(text: string): string[] {
  return text.split("\n").flatMap((l) =>
    wordsOf(
      l
        .replace(/^\s*(?:\[[^\]]*\]\s*)*(?:#+ |- |\d+\. )?/u, "")
        .replace(/[↵|]/gu, " ")
        .replace(/\*\*/gu, ""),
    ),
  );
}

/** The share of `a`'s words that `b` holds in the same order: their longest common run over `a`'s length. */
export function inOrder(a: readonly string[], b: readonly string[]): number {
  if (a.length === 0) return 1;
  let row = new Array<number>(b.length + 1).fill(0);
  for (const x of a) {
    const next = new Array<number>(b.length + 1).fill(0);
    for (let j = 1; j <= b.length; j++)
      next[j] = x === b[j - 1] ? (row[j - 1] ?? 0) + 1 : Math.max(row[j] ?? 0, next[j - 1] ?? 0);
    row = next;
  }
  return (row[b.length] ?? 0) / a.length;
}

const HEADING = /^(?:Title|Heading([1-9]))$/u;

/** Each heading as "level words" (Title as 0), and each list paragraph as "level words", in order. */
export function outline(f: WordFacts): { headings: string[]; items: string[] } {
  const words = (p: WordParagraph): string => wordsOf(p.text).join(" ");
  return {
    headings: f.paragraphs.flatMap((p) => {
      const m = HEADING.exec(p.style ?? "");
      return m === null ? [] : [`${m[1] ?? "0"} ${words(p)}`];
    }),
    items: f.paragraphs.flatMap((p) => (p.level === null ? [] : [`${p.level} ${words(p)}`])),
  };
}

/** How many of `made`'s entries stand in `source` in the same order. */
const same = (made: readonly string[], source: readonly string[]): number =>
  Math.round(inOrder(made, source) * made.length);

/** Entries made against the source's: how many, how many stand in the source's in order, and the source's count. */
const against = (made: readonly string[], source: readonly string[] | null) => ({
  made: made.length,
  same: source === null ? 0 : same(made, source),
  source: source?.length ?? null,
});

export interface Measured {
  /** The PDF's words the Word body holds in order, and the Word body's the PDF holds. */
  readonly pdfInWord: number;
  readonly wordInPdf: number;
  readonly textBoxes: number;
  readonly frames: number;
  readonly breaks: number;
  readonly paragraphs: { readonly made: number; readonly source: number | null };
  /** The source's line breaks inside paragraphs: lines a Word file made from its PDF holds as paragraphs. */
  readonly breaksIn: { readonly source: number | null };
  readonly headings: { readonly made: number; readonly same: number; readonly source: number | null };
  readonly items: { readonly made: number; readonly same: number; readonly source: number | null };
}

/** A Word file made from a PDF whose words are `pdfWords`, measured; against `source` when known. */
export function measured(pdfWords: readonly string[], made: WordFacts, source: WordFacts | null): Measured {
  const body = made.paragraphs.flatMap((p) => wordsOf(p.text));
  const m = outline(made);
  const s = source === null ? null : outline(source);
  return {
    pdfInWord: inOrder(pdfWords, body),
    wordInPdf: inOrder(body, pdfWords),
    textBoxes: made.textBoxes,
    frames: made.frames,
    breaks: made.breaks,
    paragraphs: { made: made.paragraphs.length, source: source?.paragraphs.length ?? null },
    breaksIn: { source: source?.breaks ?? null },
    headings: against(m.headings, s?.headings ?? null),
    items: against(m.items, s?.items ?? null),
  };
}
