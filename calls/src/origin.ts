// origin: which of some earlier versions a file was made from that came back from another program, by what stands in
// them: the paragraphs of a document or a deck, the cells of a workbook. The version it was made from differs from it by
// what was done there alone; any other differs by that and by what lies between the two versions.
import { DEFAULT_LIMITS, kindOfBytes, openPackage, packageParts, type PackageKind } from "@agentic-office/service/core";
import type { Origin, Refused } from "./types.ts";

/** What stands in a file, each thing with how often: first by its words, then by its markup. */
interface Content {
  readonly words: ReadonlyMap<string, number>;
  readonly markup: ReadonlyMap<string, number>;
}

const FORMATS: Readonly<Record<PackageKind, Origin["format"]>> = { wordprocessing: "word", spreadsheet: "workbook", presentation: "deck" };
const KINDS = Object.keys(FORMATS) as PackageKind[];
/** Of all that stands in the two files, so much must be in both, by its length, for one to be made from the other. */
const SHARED = 0.3;

const add = (to: Map<string, number>, key: string): void => void to.set(key, (to.get(key) ?? 0) + 1);
const textIn = (xml: string, tag: string): string => [...xml.matchAll(new RegExp(`<${tag}(?:\\s[^>]*)?>([^<]*)<`, "gu"))].map((m) => m[1]).join("");
/** What each saving of a file writes anew. */
const NOISE = /\s(?:\w+:rsid\w*|w14:(?:paraId|textId)|spans|xml:space)="[^"]*"|<w:(?:proofErr|lastRenderedPageBreak)\b[^>]*>/gu;

function contentOf(bytes: Uint8Array): Content | null {
  const read = openPackage(bytes, DEFAULT_LIMITS, KINDS);
  if (!read.ok) return null;
  const [words, markup] = [new Map<string, number>(), new Map<string, number>()];
  const parts = packageParts(read.doc).flatMap((p) => (p.xml === null ? [] : [{ name: p.name as string, type: p.contentType ?? "", text: p.xml.text }]));
  const strings = parts.filter((p) => /sharedStrings\+xml$/u.test(p.type)).flatMap((p) => [...p.text.matchAll(/<si>(.*?)<\/si>|<si\/>/gsu)].map((m) => textIn(m[1] ?? "", "t")));
  for (const p of parts) {
    if (/worksheet\+xml$/u.test(p.type)) {
      for (const [cell, ref = "", more = "", inner = ""] of p.text.matchAll(/<c r="([A-Z]+\d+)"([^>]*?)(?:\/>|>(.*?)<\/c>)/gsu)) {
        const value = /\st="s"/u.test(more) ? (strings[Number(textIn(inner, "v"))] ?? "") : `${textIn(inner, "v")}${textIn(inner, "t")}`;
        const formula = textIn(inner, "f");
        if (value + formula !== "") add(words, `${p.name} ${ref} ${value} =${formula}`);
        add(markup, `${p.name} ${cell.replace(NOISE, "")}`);
      }
    } else if (/(?:document\.main|template\.main|header|footer|footnotes|endnotes|comments|slide|notesSlide)\+xml$/u.test(p.type)) {
      const tag = p.type.includes("wordprocessing") ? "w" : "a";
      for (const [para] of p.text.matchAll(new RegExp(`<${tag}:p[\\s>].*?</${tag}:p>`, "gsu"))) {
        const said = textIn(para, `${tag}:t`);
        if (said !== "") add(words, said);
        add(markup, para.replace(NOISE, ""));
      }
    }
  }
  return { words, markup };
}

const size = (of: ReadonlyMap<string, number>): number => [...of].reduce((n, [k, times]) => n + (k.length + 1) * times, 0);
/** How much stands in one of two and not in the other. */
function apart(a: ReadonlyMap<string, number>, b: ReadonlyMap<string, number>): number {
  let out = 0;
  for (const [k, n] of a) out += (k.length + 1) * Math.max(0, n - (b.get(k) ?? 0));
  for (const [k, n] of b) out += (k.length + 1) * Math.max(0, n - (a.get(k) ?? 0));
  return out;
}

/** The words of what stands in one of two and not in the other, each with how often. */
function singly(of: ReadonlyMap<string, number>, other: ReadonlyMap<string, number>): Map<string, number> {
  const out = new Map<string, number>();
  for (const [line, n] of of) for (let k = other.get(line) ?? 0; k < n; k++) for (const w of line.split(/\s+/u)) if (w !== "") add(out, w);
  return out;
}

const same = (a: Uint8Array, b: Uint8Array): boolean => a.length === b.length && a.every((x, k) => x === b[k]);
const begins = (a: Uint8Array, b: Uint8Array): boolean => a.length >= b.length && b.every((x, k) => x === a[k]);
const isPdf = (bytes: Uint8Array): boolean => new TextDecoder("latin1").decode(bytes.subarray(0, 1024)).includes("%PDF-");
const refused = (code: string, said: string): Refused => ({ ok: false, refused: [{ edit: null, code, said }] });

/** Which of `earlier` the file `theirs` was made from. */
export function originOf(theirs: Uint8Array, earlier: readonly Uint8Array[]): Origin | Refused {
  const kind = kindOfBytes(theirs, DEFAULT_LIMITS);
  const equal = earlier.flatMap((e, k) => (same(e, theirs) ? [k] : []));
  if (kind === null && isPdf(theirs)) {
    // A program that adds to a PDF leaves the bytes it had first in the file.
    const [first] = earlier.flatMap((e, k) => (isPdf(e) && begins(theirs, e) ? [k] : [])).sort((a, b) => (earlier[b]?.length ?? 0) - (earlier[a]?.length ?? 0));
    if (first === undefined) return refused("origin_untold", "Which version a PDF was made from is told only where it holds that version's bytes, and this one holds none of them.");
    return { ok: true, format: "pdf", index: equal.at(-1) ?? first, sure: equal.length < 2 };
  }
  const mine = kind === null ? null : contentOf(theirs);
  if (kind === null || mine === null) return refused("file_unreadable", "`theirs` is no Word document, workbook, deck or PDF that can be read.");
  const format = FORMATS[kind];
  if (equal.length > 0) return { ok: true, format, index: equal.at(-1) ?? null, sure: equal.length === 1 };
  const all = earlier.flatMap((e, index) => {
    const content = kindOfBytes(e, DEFAULT_LIMITS) === kind ? contentOf(e) : null;
    if (content === null) return [];
    const [words, single, markup] = [apart(content.words, mine.words), apart(singly(content.words, mine.words), singly(mine.words, content.words)), apart(content.markup, mine.markup)];
    const both = size(content.words) + size(mine.words);
    return both > 0 && words > both * (1 - SHARED) ? [] : [{ index, words, single, markup }];
  });
  // Of two versions that are as many lines away, it is the one that is fewer words away in those lines.
  all.sort((a, b) => a.words - b.words || a.single - b.single || a.markup - b.markup || b.index - a.index);
  const [best, next] = all;
  return { ok: true, format, index: best?.index ?? null, sure: best !== undefined && (next === undefined || next.words !== best.words || next.single !== best.single || next.markup !== best.markup) };
}
