// Papers bound into one PDF: a list of them in front, each line a link to its paper and each paper with a bookmark of its
// name over its own, and a number on every page. The pages themselves are copied as they are (core/pdf/pages); the list
// and the numbers are the only things drawn.
import type { ObjRef, StampAt } from "@agentic-office/types";
import type { PagesFacts } from "@agentic-office/contracts";
import { zlibSync } from "fflate";
import { num, stringOf } from "../fill/appearance.ts";
import { fontFrom, type DrawFont } from "../fill/fonts.ts";
import { printedFont } from "../notes/printed.ts";
import { userBox, userPoint } from "../notes/space.ts";
import { newRef, openObjects, PDF_NULL, pdfArray, pdfDict, pdfName, pdfNum, pdfRef, pdfStream, type ObjectChange, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { latin1Bytes } from "../objects/syntax.ts";
import { blankSource, pageCountOf, pdfFrom, type PageGiver, type PdfMade } from "../pages/index.ts";
import { pageTree } from "../read/index.ts";
import { displaySize, type PageNode } from "../read/pages.ts";
import { openingStream, pageAfter, stampMark } from "../stamp/page.ts";
import { listPages, type ListFonts, type ListPage } from "./list.ts";
import { NUMBER_SIZE, numberPlaces } from "./numbers.ts";

export interface BundleAsk {
  readonly papers: readonly PageGiver[];
  /** The title of the list in front; null for no list. */
  readonly list: string | null;
  /** The first page's number as it shows, "1", "- 1 -" or "Page 1 of 9", and where; null for none. */
  readonly numbers: { readonly first: string; readonly at: StampAt } | null;
  readonly about: { readonly title: string | null; readonly author: string | null; readonly made: Date };
}

export type BundleMade =
  | {
      readonly ok: true;
      readonly bytes: Uint8Array;
      readonly facts: PagesFacts;
      /** How many pages the list takes, and how many each paper has. */
      readonly front: number;
      readonly counts: readonly number[];
      /** The pages, from 1, whose number lies over words or fields of theirs, and those too small for one. */
      readonly over: readonly number[];
      readonly cut: readonly number[];
    }
  | Extract<PdfMade, { ok: false }>
  | { readonly ok: false; readonly why: "letters"; readonly letters: readonly string[] };

const standard = (name: string): PdfValue =>
  pdfDict([["Type", pdfName("Font")], ["Subtype", pdfName("Type1")], ["BaseFont", pdfName(name)], ["Encoding", pdfName("WinAnsiEncoding")]]);
const [PLAIN, BOLD] = ["Helvetica", "Helvetica-Bold"].map(standard) as [PdfValue, PdfValue];

/** "Page 1 of 9", "1/9", "Page 1 (of 9)": the number, and after it the count of all pages. */
const OF_ALL = /^(?<before>.*?)(?<own>\d+)(?<between>\s*[([]?\s*(?:\/|\||(?:out )?of|von|v\.|de|sur|di|van|av|af|z|из)\s*)\d+(?<after>\D*)$/isu;
/** "1", "Page 1.", "2027-001": of several numbers the last one counts. */
const LAST = /^(?<before>.*?)(?<own>\d+)(?<after>\D*)$/su;

export interface PageNumber {
  readonly text: string;
  /** What a list says for it: "1" of "Page 1 of 9", and "2027-001" as a whole. */
  readonly own: string;
}

/** The number on each page, the first page's as given; in "Page 1 of 9" the count of all pages is the file's own. */
export function pageNumbers(first: string, count: number): PageNumber[] {
  const { before = "", own = "1", between = "", after = "" } = (OF_ALL.exec(first) ?? LAST.exec(first))?.groups ?? {};
  const from = BigInt(own);
  const all = between === "" ? "" : `${between}${from + BigInt(count - 1)}`;
  const head = /[\p{L}\d][^\s([]*$/u.exec(before)?.[0] ?? "";
  return Array.from({ length: count }, (_, k) => {
    const n = String(from + BigInt(k)).padStart(own.length, "0");
    return { text: `${before}${n}${all}${after}`, own: `${head}${n}` };
  });
}

/** A page of A4, or of the size of the first paper's first page where that is one that stands upright. */
async function sizeOf(paper: PageGiver | undefined): Promise<{ readonly w: number; readonly h: number }> {
  const a4 = { w: 595.28, h: 841.89 };
  const opened = paper === undefined ? null : await openObjects(paper.bytes);
  const page = opened?.ok === true ? pageTree(opened.doc)[(paper?.pages?.[0]?.from ?? 1) - 1] : undefined;
  const own = page === undefined || page.userUnit !== 1 ? a4 : displaySize(page);
  return own.w >= 400 && own.w <= 900 && own.h >= own.w ? own : a4;
}

const missingIn = (font: DrawFont, texts: readonly string[]): string[] => [...new Set(texts.flatMap((t) => font.encode(t).missing))];

export async function bundlePdf({ papers, list, numbers, about }: BundleAsk): Promise<BundleMade> {
  const counts: number[] = [];
  for (const p of papers) {
    const count = await pageCountOf(p.bytes);
    counts.push(p.pages !== null ? p.pages.reduce((n, s) => n + (s.to ?? s.from) - s.from + 1, 0) : typeof count === "string" ? 0 : count.count);
  }
  const size = await sizeOf(papers[0]);
  const blank = await blankSource(size.w, size.h);
  const fonts: ListFonts = { plain: printedFont(blank.doc), bold: fontFrom(blank.doc, "AOBold", BOLD) ?? printedFont(blank.doc) };
  const letters = missingIn(fonts.plain, [...(list === null ? [] : [list, ...papers.map((p) => p.name)]), ...(numbers === null ? [] : [numbers.first])]);
  if (letters.length > 0) return { ok: false, why: "letters", letters };
  const total = counts.reduce((a, b) => a + b, 0);
  let front: ListPage[] = [];
  // How many pages the list takes moves the papers, and so what it says of them.
  const listed = (times: number, title: string): ListPage[] => {
    const shown = numbers === null ? null : pageNumbers(numbers.first, times + total);
    let at = times;
    const entries = papers.map((p, k) => {
      const page = shown?.[at]?.own ?? String(at + 1);
      at += counts[k] ?? 0;
      return { name: p.name, page };
    });
    return listPages(title, entries, fonts, size);
  };
  if (list !== null) {
    // Higher numbers take no less room, so the pages of the list only grow.
    let times = 1;
    while ((front = listed(times, list)).length !== times) times = front.length;
  }
  const titled = list === null ? papers : papers.map((p) => ({ ...p, bookmark: p.name }));
  const made = await pdfFrom(titled, { page: { ...blank, ...(list === null ? {} : { bookmark: list }) }, times: front.length, about });
  if (!made.ok) return made;
  const opened = await openObjects(made.bytes);
  if (!opened.ok) throw new Error(`the bound file does not open: ${opened.refusal.reason}`);
  const taken = made.taken.map((t) => t.pages.length);
  const drawn = decorated(opened.doc, front, taken, fonts, numbers);
  return { ok: true, bytes: drawn.bytes, facts: made.facts, front: front.length, counts: taken, over: drawn.over, cut: drawn.cut };
}

type Next = (value: PdfValue) => ObjRef;

/** One page of the list: its words as its content, and a link over each entry. */
function listPage(page: PageNode, own: ListPage, fonts: ListFonts, targets: readonly (PageNode | undefined)[], next: Next, resources: PdfValue): PdfValue {
  const { h } = displaySize(page);
  const words = own.words.map((w) => {
    const font = w.bold ? fonts.bold : fonts.plain;
    return `BT /${w.bold ? "AOBold" : "AOPlain"} ${num(w.size)} Tf 0 g 1 0 0 1 ${num(w.x)} ${num(h - w.base)} Tm ${stringOf(font, font.encode(w.text).codes)} Tj ET`;
  });
  const content = next(pdfStream([["Filter", pdfName("FlateDecode")]], zlibSync(latin1Bytes(`${words.join("\n")}\n`))));
  const links = own.links.flatMap((l): PdfValue[] => {
    const to = targets[l.entry];
    if (to === undefined) return [];
    const [x, y] = userPoint(to, 0, 0);
    const dest = pdfArray([pdfRef(to.ref), pdfName("XYZ"), pdfNum(x), pdfNum(y), PDF_NULL]);
    const rect = pdfArray(userBox(page, l).map(pdfNum));
    return [pdfRef(next(pdfDict([["Type", pdfName("Annot")], ["Subtype", pdfName("Link")], ["Rect", rect], ["Border", pdfArray([0, 0, 0].map(pdfNum))], ["Dest", dest]])))];
  });
  return pdfDict([...page.dict, ["Contents", pdfRef(content)], ["Resources", resources], ["Annots", pdfArray(links)]]);
}

/** The list's words and links, and each page's number, put on the pages of the bound file. */
function decorated(doc: ObjectDoc, front: readonly ListPage[], counts: readonly number[], fonts: ListFonts, numbers: BundleAsk["numbers"]): { readonly bytes: Uint8Array; readonly over: readonly number[]; readonly cut: readonly number[] } {
  const pages = pageTree(doc);
  const fresh: ObjectChange[] = [];
  const next: Next = (value) => {
    fresh.push({ ref: "new", value, why: "stamp" });
    return newRef(doc, fresh.length - 1);
  };
  const once = (value: () => PdfValue): (() => ObjRef) => {
    let ref: ObjRef | null = null;
    return () => (ref ??= next(value()));
  };
  const helvetica = once(() => PLAIN);
  let at = front.length;
  const targets = counts.map((n) => pages[(at += n) - n]);
  const values = new Map<ObjRef, PdfValue>();
  const texts = numbers === null ? [] : pageNumbers(numbers.first, pages.length).map((n) => n.text);
  const places = numbers === null ? [] : numberPlaces(doc, pages, texts, numbers.at, fonts.plain);
  if (front.length > 0) {
    const resources = pdfDict([["Font", pdfDict([["AOPlain", pdfRef(helvetica())], ["AOBold", pdfRef(next(BOLD))]])]]);
    front.forEach((own, k) => {
      const [page, place] = [pages[k], places[k]];
      const number = place === undefined ? [] : [{ text: texts[k] ?? "", size: NUMBER_SIZE, x: place.box.x0, base: place.box.top + place.base, bold: false }];
      if (page !== undefined) values.set(page.ref, listPage(page, { ...own, words: [...own.words, ...number] }, fonts, targets, next, resources));
    });
  }
  const [over, cut]: [number[], number[]] = [[], []];
  if (numbers !== null) {
    const make = { stream: next, opening: once(openingStream), helvetica };
    places.forEach((place, k) => {
      const page = pages[k];
      const own = page === undefined ? null : doc.get(page.ref);
      if (page === undefined || own === null || values.has(page.ref)) return;
      if (place.cut) cut.push(k + 1);
      else if (place.over) over.push(k + 1);
      const mark = stampMark(page, { at: numbers.at, box: place.box, base: place.base, size: NUMBER_SIZE, font: fonts.plain, kept: false, text: texts[k] ?? "", white: place.white });
      values.set(page.ref, pageAfter(doc, { stamps: [], answers: [] }, own, page.resources, { cuts: [], marks: [mark] }, make));
    });
  }
  const changes: ObjectChange[] = [...values].map(([ref, value]) => ({ ref, value, why: "stamp" }));
  if (changes.length === 0) return { bytes: doc.bytes, over, cut };
  return { bytes: doc.rewrite(new Set(doc.refs()), [...changes, ...fresh]), over, cut };
}
