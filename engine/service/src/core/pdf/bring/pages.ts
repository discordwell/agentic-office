// Whether a page is the same page in two copies of a PDF, so that a note at a place on one stands at the same words on
// the other: the same size, the same words at the same places, and where it has none, the same pictures.
import type { PdfValue } from "../objects/index.ts";
import { dictOf, sameValue, type ObjectDoc } from "../objects/index.ts";
import { displaySize, pageTree, type PageModel, type PageNode } from "../read/index.ts";
import { contentStreams } from "../read/pages.ts";
import { at, nameAt, resolve } from "../read/values.ts";
import type { BringFile } from "./annots.ts";

/** How a copy's page differs from the file's, with what each has there. */
export type PageDiffers =
  /** The file has no such page. */
  | { readonly why: "none" }
  | { readonly why: "size"; readonly file: string; readonly copy: string }
  | { readonly why: "turned" }
  /** The first line that reads otherwise, "" where one of them ends. */
  | { readonly why: "words"; readonly file: string; readonly copy: string }
  /** The same words, elsewhere on the page. */
  | { readonly why: "moved" }
  /** Neither page has words, and what they draw is not the same. */
  | { readonly why: "drawing" };

const POINT = 1;
/** A line may stand this far off where another program wrote the copy's text again. */
const LINE = 3;

const squeezed = (s: string): string => s.replace(/\s+/gu, " ").trim();
const wordsOf = (p: PageModel): string[] => p.lines.map((l) => squeezed(l.text)).filter((t) => t !== "");

/** The pictures a page's resources hold, a form's in them too, as stored. */
function pictures(doc: ObjectDoc, resources: PdfValue | null, depth = 0): PdfValue[] {
  const held = dictOf(at(doc, resources, "XObject"));
  if (held === null || depth > 8) return [];
  return [...held.values()].flatMap((v) => {
    const x = resolve(doc, v);
    if (x?.t !== "stream") return [];
    return nameAt(doc, x, "Subtype") === "Image"
      ? [{ t: "str" as const, v: x.v.raw }]
      : pictures(doc, at(doc, x, "Resources"), depth + 1);
  });
}

/** What a page's content streams say, as text; null where one cannot be read. */
function contentOf(doc: ObjectDoc, page: PageNode): string | null {
  const parts = contentStreams(doc, page).map((s) => doc.decoded(s));
  return parts.every((x) => x instanceof Uint8Array)
    ? parts.map((x) => new TextDecoder("latin1").decode(x)).join("\n").trim()
    : null;
}

/**
 * Whether two pages with no words draw the same: the same pictures, as a scan's page is its picture, however a program
 * wrote its content again; or the same content where they draw none.
 */
function sameDrawing(file: BringFile, copy: BringFile, i: number): boolean {
  const [a, b] = [pageTree(file.doc)[i], pageTree(copy.doc)[i]];
  if (a === undefined || b === undefined) return false;
  const [mine, theirs] = [pictures(file.doc, a.resources), pictures(copy.doc, b.resources)];
  if (mine.length === 0 && theirs.length === 0) {
    const [x, y] = [contentOf(file.doc, a), contentOf(copy.doc, b)];
    return x !== null && x === y;
  }
  return (
    mine.length === theirs.length && mine.every((x) => theirs.some((y) => sameValue(x, y)))
  );
}

function moved(a: PageModel, b: PageModel): boolean {
  const [from, to] = [a.boxes.crop, b.boxes.crop];
  if (Math.abs(from[0] - to[0]) > POINT || Math.abs(from[1] - to[1]) > POINT) return true;
  if (a.lines.length !== b.lines.length) return false;
  return a.lines.some((l, i) => {
    const r = b.lines[i]?.rect ?? l.rect;
    return Math.abs(l.rect.x0 - r.x0) > LINE || Math.abs(l.rect.bottom - r.bottom) > LINE;
  });
}

/** How page `i` of the copy differs from page `i` of the file; null for the same page. */
export function pageDiffers(file: BringFile, copy: BringFile, i: number): PageDiffers | null {
  const [a, b] = [file.model.pages[i], copy.model.pages[i]];
  if (a === undefined || b === undefined) return { why: "none" };
  if (a.rotate !== b.rotate) return { why: "turned" };
  const [s, t] = [displaySize(a), displaySize(b)];
  if (Math.abs(s.w - t.w) > POINT || Math.abs(s.h - t.h) > POINT || a.userUnit !== b.userUnit)
    return { why: "size", file: a.size, copy: b.size };
  const [mine, theirs] = [wordsOf(a), wordsOf(b)];
  if (mine.join(" ") !== theirs.join(" ")) {
    const k = mine.findIndex((l, n) => l !== theirs[n]);
    const at = k < 0 ? mine.length : k;
    return { why: "words", file: mine[at] ?? "", copy: theirs[at] ?? "" };
  }
  if (moved(a, b)) return { why: "moved" };
  return mine.length === 0 && !sameDrawing(file, copy, i) ? { why: "drawing" } : null;
}
