// The count that proves a Word file made from a PDF whole: every word a person sees on the PDF's pages, taken from
// PDFium's characters and not from the lines the file was read from, is a word of the finished file or is named in the
// receipt. What is in neither is lost, and is named with its page.
import type { EngineDoc } from "@agentic-office/contracts";
import { DEFAULT_LIMITS, openPackage, packageParts, partXml } from "../../core/opc/index.ts";
import { coveredChars, hasScan, unseen } from "../../core/pdf/read/hidden.ts";
import type { PdfModel } from "../../core/pdf/read/index.ts";
import { placedChars, type PlacedChar } from "../../core/pdf/read/lines.ts";
import { runsLeft } from "../../core/styles/direction.ts";
import { displaySize } from "../../core/pdf/read/pages.ts";
import { withShown } from "../../core/pdf/read/white.ts";

/** Words on a page of the PDF, from 1. */
export interface OnPage {
  readonly page: number;
  readonly text: string;
}

/** A word of the PDF the finished file does not have as it stands there. */
export interface LostWord extends OnPage {
  /** The words the file has it as, blanks between, given where it has all its letters. */
  readonly parted?: string;
}

/** What the count holds the finished file against. */
export interface Count {
  /** Every word the pages show, in the order the file draws them. */
  readonly printed: readonly OnPage[];
  /** Words the receipt names as left out, or that Word repeats for itself, on their page, each time they stand there. */
  readonly named: readonly OnPage[];
  /** Words of the pages' heads and feet a header or a footer holds once, and as what: "Page # of #", "#" a field. */
  readonly heads: readonly (OnPage & { readonly shape: string })[];
  /** The bullets the PDF prints before the file's list items, which Word draws in a sign of its own. */
  readonly bullets: readonly string[];
}

/** Dots or strokes that lead to a figure or stand for an answer: no word. */
const LEADER = /^[_.\u2026\u00b7]{3,}$/u;

/** Whether a character starts a word after the last: a blank or a line's end between, or a gap. */
function starts(last: PlacedChar, p: PlacedChar): boolean {
  const size = Math.max(last.c.size, p.c.size);
  // A word of Hebrew or Arabic goes on to the left of its last letter.
  const gap = Math.min(Math.abs(p.from - last.to), runsLeft(p.c.ch) || runsLeft(last.c.ch) ? Math.abs(last.from - p.to) : Infinity);
  return p.i !== last.i + 1 || p.dir !== last.dir || gap > 0.8 * size || Math.abs(p.base - last.base) > size;
}

/** The words a person sees on each page: none that is invisible, white on white, under a box or off the page. */
export async function printedWords(engine: EngineDoc, model: PdfModel): Promise<OnPage[]> {
  const out: OnPage[] = [];
  for (const [k, page] of model.pages.entries()) {
    if (k >= engine.pageCount) break;
    const [chars, objects] = [await engine.chars(k), await engine.objects(k)];
    const { w, h } = displaySize(page);
    const scan = hasScan(objects, w, h);
    const shown = await withShown({ page: k + 1, chars, objects, w, h }, engine);
    const covered = coveredChars(shown);
    let word = "";
    let last: PlacedChar | null = null;
    const end = (): void => {
      if (word !== "" && !LEADER.test(word)) out.push({ page: k + 1, text: word });
      word = "";
    };
    for (const p of placedChars(chars, { w, h, rotate: page.rotate })) {
      if (covered.has(p.i) || unseen(p, shown, scan)) continue;
      if (last !== null && starts(last, p)) end();
      word += p.c.ch;
      last = p;
    }
    end();
  }
  return out;
}

/** Marks no reader sees as part of a word, signs of a bullet font, and the ways one hyphen or quotation mark is written. */
const plain = (s: string): string =>
  s
    .normalize("NFKC")
    .replace(/[\u00ad\u200b-\u200f\u202a-\u202e\u2060-\u2069\ufeff\ue000-\uf8ff]/gu, "")
    .replace(/[\u2010\u2011]/gu, "-")
    .replace(/[\u2018\u2019\u201a\u2032]/gu, "'")
    .replace(/[\u201c\u201d\u201e\u2033]/gu, '"');

/** What a word is known by: a bracket's side, the order of letters that run left and a stop's side of a number among them are a PDF's maker's own. */
const key = (w: string): string => ([...w].some(runsLeft) ? [...sideless(w)].sort().join("") : stopLast(sideless(w)));
const sideless = (w: string): string => w.replace(/[()[\]{}<>]/gu, "|");
const stopLast = (w: string): string => w.replace(/^([.,:;!?|]+)(\P{L}*)$/u, "$2$1");

const wordsIn = (s: string): string[] => plain(s).split(/\s+/u).filter((w) => w !== "");

const ENTITIES: Readonly<Record<string, string>> = { lt: "<", gt: ">", quot: '"', apos: "'", amp: "&" };

/** The words a part of a Word file holds, a paragraph, a tab and a line break each ending one. */
function partWords(xml: string): string[] {
  const text = xml.replace(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>|<w:noBreakHyphen\/>|<\/w:p>|<w:tab\/>|<w:(?:br|cr)[ /][^>]*>|<[^>]*>/gu, (tag, t: string | undefined) =>
    t !== undefined ? t : tag === "<w:noBreakHyphen/>" ? "-" : /^<(?:\/w:p>|w:tab\/|w:br|w:cr)/u.test(tag) ? " " : "",
  );
  return wordsIn(
    text
      .replace(/&#x([0-9a-f]+);/giu, (_, n: string) => String.fromCodePoint(Number.parseInt(n, 16)))
      .replace(/&#(\d+);/gu, (_, n: string) => String.fromCodePoint(Number(n)))
      .replace(/&(lt|gt|quot|apos|amp);/gu, (_, e: string) => ENTITIES[e] ?? ""),
  );
}

const STORY = /(?:^|\/)(?:document|footnotes|endnotes)\.xml$/u;
const HEAD = /(?:^|\/)(?:header|footer)\d*\.xml$/u;
const FIELD = /<w:fldChar w:fldCharType="begin"\/>[\s\S]*?<w:fldChar w:fldCharType="end"\/>/gu;

/** The words of a Word file: its body's and its notes'; and each header's and footer's, a field "#". */
function fileWords(bytes: Uint8Array): { readonly body: string[]; readonly heads: string[] } {
  const opened = openPackage(bytes, DEFAULT_LIMITS);
  if (!opened.ok) return { body: [], heads: [] };
  const texts = (of: RegExp): string[] =>
    packageParts(opened.doc).flatMap((p) => {
      const read = of.test(p.name) ? partXml(opened.doc, p.name) : undefined;
      return read?.ok === true ? [read.xml.text] : [];
    });
  const heads = texts(HEAD).map((xml) => partWords(xml.replace(FIELD, "</w:r><w:r><w:t>#</w:t>")).join(" "));
  return { body: texts(STORY).flatMap(partWords), heads };
}

/** `words` without one of each of `taken`, a word that stands there twice taken twice. */
function without(words: readonly string[], taken: readonly string[]): string[] {
  const left = new Map<string, number>();
  for (const w of taken) left.set(key(w), (left.get(key(w)) ?? 0) + 1);
  return words.filter((w) => {
    const n = left.get(key(w)) ?? 0;
    if (n > 0) left.set(key(w), n - 1);
    return n === 0;
  });
}

/** Whether a blank stands in a word or a number, between two letters or two figures: a formula's signs may stand apart. */
const cutInside = (as: string): boolean => /\p{L} \p{L}|\p{N} \p{N}/u.test(as);

/** The words of `words` that stand in `body` as two words or more, one after another, and what they stand there as. */
function partedIn(words: readonly string[], body: readonly string[]): Map<string, string> {
  const places = new Map<string, number[]>();
  for (const [i, w] of body.entries()) places.set(w, [...(places.get(w) ?? []), i]);
  const from = (w: string, i: number): string | null => {
    let end = i;
    for (let left = w; left !== ""; end++) {
      const piece = body[end];
      if (piece === undefined || !left.startsWith(piece)) return null;
      left = left.slice(piece.length);
    }
    return body.slice(i, end).join(" ");
  };
  return new Map(
    [...new Set(words)].flatMap((w) => {
      const starts = [...w].slice(0, -1).flatMap((_, n, all) => places.get(all.slice(0, n + 1).join("")) ?? []);
      const as = starts.flatMap((i) => from(w, i) ?? [])[0];
      return as === undefined || !cutInside(as) ? [] : [[w, as] as const];
    }),
  );
}

/** Where a word that is there fewer times than printed is lost: the places whose neighbours the file does not have beside it. */
function lostPlaces(printed: readonly OnPage[], file: readonly string[], lost: readonly string[]): number[] {
  const pairs = new Set(file.map((w, k) => `${w} ${file[k + 1] ?? ""}`));
  const kept = (k: number): number => {
    const [a, w, b] = [printed[k - 1]?.text ?? "", printed[k]?.text ?? "", printed[k + 1]?.text ?? ""];
    return Number(pairs.has(`${a} ${w}`)) + Number(pairs.has(`${w} ${b}`));
  };
  const counts = new Map<string, number>();
  for (const w of lost) counts.set(w, (counts.get(w) ?? 0) + 1);
  return [...counts].flatMap(([w, n]) =>
    printed
      .flatMap((p, k) => (p.text === w ? [k] : []))
      .sort((a, b) => kept(a) - kept(b) || a - b)
      .slice(0, n),
  ).sort((a, b) => a - b);
}

/** The PDF's words, the two halves of one that a line's end parts at a hyphen as the one word `body` has, its hyphen there or not. */
function halvesJoined(printed: readonly OnPage[], body: readonly string[]): OnPage[] {
  const has = new Set(body);
  const out: OnPage[] = [];
  for (let k = 0; k < printed.length; k++) {
    const p = printed[k] as OnPage;
    const next = /[\p{L}\p{N}]-$/u.test(p.text) ? printed[k + 1] : undefined;
    const whole = next === undefined ? undefined : [p.text + next.text, p.text.slice(0, -1) + next.text].find((w) => has.has(w));
    out.push(whole === undefined ? p : { page: p.page, text: whole });
    if (whole !== undefined) k++;
  }
  return out;
}

/**
 * The PDF's words that are neither in the Word file nor named in the receipt, or that blanks part there, by page, in the
 * order it draws them.
 * `numbers`: the numbers and letters Word writes before the file's list items, as the file numbers them.
 */
export function lostWords(count: Count, file: Uint8Array, numbers: readonly string[]): LostWord[] {
  const inFile = fileWords(file);
  const headed = count.heads.filter((h) => inFile.heads.some((text) => text.includes(wordsIn(h.shape).join(" "))));
  const printed = count.printed.flatMap((p) => wordsIn(p.text).map((text) => ({ page: p.page, text })));
  const named = new Map<number, string[]>();
  for (const n of [...count.named, ...headed]) named.set(n.page, [...(named.get(n.page) ?? []), ...wordsIn(n.text)]);
  const pages = [...new Set(printed.map((p) => p.page))];
  const left = pages.flatMap((page) => {
    const words = printed.filter((p) => p.page === page).map((p) => p.text);
    return without(words, named.get(page) ?? []).map((text) => ({ page, text }));
  });
  const asked = halvesJoined(left, inFile.body);
  const words = asked.map((p) => p.text);
  const held = [...inFile.body, ...[...count.bullets, ...numbers].flatMap(wordsIn)];
  const missing = without(words, held);
  const parted = partedIn(missing, inFile.body);
  // One word on the page may be two in the file, or two one: a word a line's end cuts, its hyphen there or not, a figure
  // and its raised mark.
  let spare = sideless(without(held, words).join(""));
  const lost = missing
    .sort((a, b) => b.length - a.length)
    .filter((w) => {
      if (parted.has(w)) return true;
      const as = [w, w.replace(/(\p{L})-$/u, "$1"), stopLast(w)].map(sideless).find((x) => spare.includes(x));
      if (as !== undefined) spare = spare.replace(as, () => "\u0000");
      return as === undefined;
    });
  return lostPlaces(asked, held, lost).flatMap((k) => {
    const word = asked[k];
    const as = parted.get(word?.text ?? "");
    return word === undefined ? [] : [{ ...word, ...(as === undefined ? {} : { parted: as }) }];
  });
}
