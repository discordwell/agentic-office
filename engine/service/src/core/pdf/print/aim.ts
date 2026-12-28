// The page a new entry of a contents list opens: as many pages from its number as the entry beside it is from its own,
// at the heading of that name, the way that entry's link or bookmark opens its page.
import { nameOf, numOf, pdfArray, pdfNum, pdfRef, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { displaySize, resolve, type PageModel, type PageNode, type PdfModel } from "../read/index.ts";
import { userPoint } from "../notes/space.ts";
import { destPage } from "../read/destinations.ts";
import { figure, type EntryWords } from "./lines.ts";

/** A title without its part's number, by letters and figures alone. */
export const titled = (s: string): string =>
  s.replace(/^[(]?(?:\d{1,3}|[A-Z])(?:\.\d+)*[.)]?\s+(?=\S)/u, "").toLowerCase().replace(/[^\p{L}\d]+/gu, " ").trim();

const headingOf = (page: PageModel | undefined, title: string): PageModel["blocks"][number] | null =>
  page?.blocks.find((b) => titled(b.text) === titled(title)) ?? page?.blocks.find((b) => b.kind === "heading") ?? null;

const ENTRY = /^(.*?\S)(?:\s*\|\s*|[\s.…·_‥]+)(\d{1,4}|[ivxlc]+)$/u;
/** The number of each entry that some lines of a page's file print, by its title. */
export function numbersIn(lines: readonly string[]): Map<string, string> {
  return new Map(
    lines.flatMap((l) => l.split(" · ")).flatMap((row) => {
      const [, title, number] = ENTRY.exec(row.trim()) ?? [];
      return title === undefined || number === undefined ? [] : [[titled(title), number] as const];
    }),
  );
}

/** The page with the title as its heading, the nearest to `guess` where more have it; `guess` itself where none has. */
function pageOf(model: PdfModel, title: string, guess: number): number {
  const has = model.pages.flatMap((p, k) => (p.blocks.some((b) => b.kind === "heading" && titled(b.text) === titled(title)) ? [k] : []));
  return has.reduce((a, b) => (Math.abs(b - guess) < Math.abs(a - guess) ? b : a), has[0] ?? guess);
}

export interface Aim {
  /** By its place in the file, from 0. */
  readonly index: number;
  /** The number its page has, as the entry beside it counts. */
  readonly number: number;
  readonly dest: PdfValue;
}

/** Where the entry `now` goes, by the destination `dest` of the entry `like`; null where the file has no such page. */
export function aimOf(doc: ObjectDoc, model: PdfModel, nodes: readonly PageNode[], dest: PdfValue | null, like: EntryWords, now: EntryWords): Aim | null {
  const beside = nodes.findIndex((n) => n.ref === destPage(dest));
  const [was, is] = [figure(like.number), figure(now.number)];
  if (dest?.t !== "array" || beside < 0 || was === null || is === null) return null;
  const guess = beside - was + is;
  const index = pageOf(model, now.title, guess);
  const [node, page, number] = [nodes[index], model.pages[index], is + index - guess];
  if (node === undefined || page === undefined) return null;
  const view = nameOf(resolve(doc, dest.v[1]));
  const y = view === "XYZ" ? 3 : view === "FitH" || view === "FitBH" ? 2 : null;
  if (y === null || page.rotate !== 0) return { index, number, dest: pdfArray([pdfRef(node.ref), ...dest.v.slice(1)]) };
  const [from, there] = [headingOf(model.pages[beside], like.title), headingOf(page, now.title)];
  const top = numOf(resolve(doc, dest.v[y]));
  // As far over its heading as the other opens over its own.
  const over = top === null || from === null || model.pages[beside] === undefined ? 0 : from.rect.top - (userPoint(model.pages[beside], 0, 0)[1] - top);
  const down = there === null ? 0 : Math.min(displaySize(page).h, Math.max(0, there.rect.top - (Math.abs(over) < 72 ? over : 0)));
  const at = pdfNum(Math.round(100 * userPoint(page, 0, down)[1]) / 100);
  return { index, number, dest: pdfArray([pdfRef(node.ref), ...dest.v.slice(1, y), at, ...dest.v.slice(y + 1)]) };
}
