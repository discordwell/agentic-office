// notes.md's stamp lines: a line of text printed on pages as part of their content, as a page number, a Bates number or
// a legend is. A stamp the file has is laid out in the same form a new one is written in, so the line is the stamp:
// changed, it is the old one taken out and the new one printed; deleted, the old one taken out. The file's stamps are
// gathered across pages into lines: one place, one size, and one text, or a number counting up one a page.
import {
  STAMP_SIZE,
  stampTexts,
  type PdfProjection,
  type PdfStampInput,
} from "@agentic-office/contracts";
import { STAMP_PLACES, type StampAt } from "@agentic-office/types";
import type { NoteChange, Problem } from "./diff.ts";

/** A stamp as notes.md lays it out: its line and what it prints. */
export interface StampEntry {
  readonly line: string;
  readonly pages: readonly number[];
  readonly at: StampAt;
  readonly text: string;
  readonly numbered: boolean;
  readonly size: number;
}

/** "1-3, 5, 7-9" from page numbers in order. */
export function pageList(pages: readonly number[], join = ", "): string {
  const runs: [number, number][] = [];
  for (const n of pages) {
    const last = runs.at(-1);
    if (last !== undefined && n === last[1] + 1) last[1] = n;
    else runs.push([n, n]);
  }
  return runs.map(([a, b]) => (a === b ? `${a}` : `${a}-${b}`)).join(join);
}

const pagesWords = (pages: readonly number[], of: number): string =>
  pages.length === of && of > 1
    ? "all pages"
    : `${pages.length === 1 ? "page" : "pages"} ${pageList(pages)}`;

const stampLine = (s: Omit<StampEntry, "line">, of: number): string =>
  `stamp on ${pagesWords(s.pages, of)}, ${s.at}, ${s.size} pt${s.numbered ? ", numbered" : ""}: ${s.text}`;

/** What of a file its stamps' lines are made from. */
export interface Stamped {
  readonly pages: readonly Pick<PdfProjection["pages"][number], "page" | "stamps">[];
  readonly facts: Pick<PdfProjection["facts"], "pageCount">;
}

/** The file's stamps as lines, in the order of their first page. */
export function stampEntries(x: Stamped): StampEntry[] {
  const groups: { at: StampAt; size: number; pages: number[]; texts: string[] }[] = [];
  for (const page of x.pages)
    for (const s of page.stamps ?? []) {
      // A group of one takes the same text or the next number; a longer one, more of what it already is.
      const g = groups.find((o) => {
        if (o.at !== s.at || o.size !== s.size || (o.pages.at(-1) ?? 0) >= page.page) return false;
        const last = o.texts.at(-1) ?? "";
        const next = stampTexts(last, true, 2)[1] === s.text && last !== s.text;
        const same = o.texts.every((t) => t === last);
        return o.texts.length === 1 ? last === s.text || next : same ? last === s.text : next;
      });
      if (g === undefined)
        groups.push({ at: s.at, size: s.size, pages: [page.page], texts: [s.text] });
      else {
        g.pages.push(page.page);
        g.texts.push(s.text);
      }
    }
  return groups.map((g) => {
    const numbered = g.texts.some((t) => t !== g.texts[0]);
    const s = { pages: g.pages, at: g.at, text: g.texts[0] ?? "", numbered, size: g.size };
    return { ...s, line: stampLine(s, x.facts.pageCount) };
  });
}

/** A place as a line may say it: "bottom right", "lower-right corner", "top center", "top", "left", "middle". */
function placeOf(words: string): StampAt | null {
  const w = words
    .toLowerCase()
    .replace(/-/gu, " ")
    .replace(/center/gu, "centre");
  const tokens = w.split(/\s+/u).filter((t) => t !== "" && t !== "corner");
  const known = new Set(["top", "upper", "bottom", "lower", "middle", "centre", "left", "right"]);
  if (tokens.length === 0 || tokens.length > 2 || !tokens.every((t) => known.has(t))) return null;
  const row = tokens.some((t) => t === "top" || t === "upper")
    ? "top"
    : tokens.some((t) => t === "bottom" || t === "lower")
      ? "bottom"
      : "middle";
  const col = tokens.includes("left") ? "left" : tokens.includes("right") ? "right" : "centre";
  const at = row === "middle" && col === "centre" ? "centre" : `${row} ${col}`;
  return STAMP_PLACES.find((p) => p === at) ?? null;
}

const PAGES =
  /^(all pages|pages? \d+(?:\s*(?:-|–|to)\s*\d+)?(?:\s*,\s*\d+(?:\s*(?:-|–|to)\s*\d+)?)*)/u;

/** A stamp line as the item that prints it, or why it is not one; `of` is the file's page count. */
function stampOf(
  line: string,
  of: number,
): { readonly input: PdfStampInput; readonly pages: number[] } | string {
  const colon = line.indexOf(": ");
  const head = line.slice("stamp on ".length, colon < 0 ? undefined : colon);
  const text = colon < 0 ? "" : line.slice(colon + 2).trim();
  const pages = PAGES.exec(head)?.[1];
  if (!line.startsWith("stamp on ") || text === "" || pages === undefined)
    return "a stamp line is `stamp on pages 1-3, bottom right, N pt, numbered: TEXT`: its pages, its place, then a size and numbered if wanted";
  let at: StampAt | null = null;
  let size = STAMP_SIZE;
  let numbered = false;
  for (const part of head
    .slice(pages.length)
    .split(",")
    .map((p) => p.trim())
    .filter((p) => p !== "")) {
    const pt = /^(\d+(?:\.\d+)?)\s*pt$/u.exec(part);
    if (pt !== null) size = Number(pt[1]);
    else if (part === "numbered") numbered = true;
    else if (at === null && placeOf(part) !== null) at = placeOf(part);
    else
      return `"${part}" is not a place, a size or numbered: a place is top left, top centre, top right, middle left, centre, middle right, bottom left, bottom centre or bottom right`;
  }
  if (at === null)
    return "it names no place: write one of top left, top centre, top right, middle left, centre, middle right, bottom left, bottom centre, bottom right";
  const all = pages === "all pages";
  const list = all
    ? "all"
    : pages
        .replace(/^pages?\s*/u, "")
        .replace(/\s*(?:–|to)\s*/gu, "-")
        .replace(/\s+/gu, "");
  const numbers = all ? Array.from({ length: of }, (_, k) => k + 1) : expand(list);
  return { input: { text, pages: list, at, numbered, size }, pages: numbers };
}

const expand = (list: string): number[] =>
  [
    ...new Set(
      list.split(",").flatMap((part) => {
        const [a, b] = part.split("-").map(Number);
        const [lo, hi] = [a ?? 0, b ?? a ?? 0];
        return Array.from({ length: Math.max(0, hi - lo + 1) }, (_, k) => lo + k);
      }),
    ),
  ].sort((x, y) => x - y);

/** Whether a stamp line prints what a laid-out stamp does: its pages, place, size and text on each page. */
function sameStamp(
  e: StampEntry,
  s: { readonly input: PdfStampInput; readonly pages: readonly number[] },
): boolean {
  const texts = (x: { text: string; numbered: boolean }, n: number): string[] =>
    stampTexts(x.text, x.numbered, n);
  return (
    e.at === s.input.at &&
    e.size === (s.input.size ?? STAMP_SIZE) &&
    e.pages.join() === s.pages.join() &&
    texts(e, e.pages.length).join("\n") ===
      texts({ text: s.input.text, numbered: s.input.numbered ?? false }, s.pages.length).join("\n")
  );
}

/** The item that takes a laid-out stamp out. */
const unstampOf = (e: StampEntry): PdfStampInput => ({
  text: e.text,
  pages: pageList(e.pages, ","),
  at: e.at,
  numbered: e.numbered,
  size: e.size,
});

/** The stamps of a file of `of` pages as notes.md lays them out. */
export interface LaidStamps {
  readonly entries: readonly StampEntry[];
  readonly of: number;
}

/**
 * notes.md's stamp lines against the layout's: a line as the layout wrote it is its stamp, never read again, so a
 * stamp another tool drew in a way ao would not stays as it is; a line that prints what a laid-out stamp does leaves
 * it; any other is a stamp to print; a laid-out stamp no line prints is taken out. A save prints its stamps whole or
 * not at all: a line that is not a stamp line holds every change of the others.
 */
export function stampsDiff(
  lines: readonly { readonly line: number; readonly text: string }[],
  laid: LaidStamps,
): { readonly stamps: NoteChange[]; readonly problems: Problem[] } {
  const kept = new Set<StampEntry>();
  const stamps: NoteChange[] = [];
  const problems: Problem[] = [];
  const changed = lines.filter(({ text }) => {
    const e = laid.entries.find((x) => !kept.has(x) && x.line === text.trim());
    if (e !== undefined) kept.add(e);
    return e === undefined;
  });
  for (const { line, text } of changed) {
    const s = stampOf(text.trim(), laid.of);
    if (typeof s === "string") {
      problems.push({ file: "notes.md", line, name: "stamp line", why: s });
      continue;
    }
    const same = laid.entries.find((e) => !kept.has(e) && sameStamp(e, s));
    if (same !== undefined) kept.add(same);
    else
      stamps.push({
        line,
        item: { stamp: s.input },
        name: "new stamp",
        text,
        file: "notes.md",
        place: null,
      });
  }
  for (const e of laid.entries.filter((x) => !kept.has(x)))
    stamps.push({
      line: null,
      item: { unstamp: unstampOf(e) },
      name: e.line,
      text: null,
      file: "notes.md",
      place: null,
    });
  const first = problems[0]?.line;
  if (first === undefined) return { stamps, problems };
  const why = `not written: a save prints its stamps together or not at all, and line ${first} is not a stamp line`;
  return {
    stamps: [],
    problems: [
      ...problems,
      ...stamps.map((c) => ({ file: "notes.md" as const, line: c.line, name: c.name, why })),
    ],
  };
}
