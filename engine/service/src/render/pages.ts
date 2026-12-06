// The pure rules of the render check: the base page of the first edited block, and which pages before it differ
// between a base's render and a draft's. Pages after the first edited page reflow, so they are not compared: this
// narrows "outside the edited pages" to the pages before. Every doubt resolves to an earlier first page, which
// compares fewer pages: a missed difference is quiet, a wrong one is a false statement.
import type {
  ChangedPage,
  LineChange,
  PageDiff,
  RenderedPages,
} from "@agentic-office/contracts/render";
import type { AnchorId } from "@agentic-office/types";
import { flattenControls, type Shown } from "../core/checks/index.ts";

/** A block as shownStories gives it, flattened in reading order. */
export type PlacedBlock = Pick<Shown, "anchor" | "scope" | "text">;

export interface EditedBlocks {
  /** The base's blocks in reading order. */
  readonly base: readonly PlacedBlock[];
  /** The draft's, which place an inserted block after the base block before it. */
  readonly draft: readonly Pick<PlacedBlock, "anchor" | "scope">[];
  /** The session's netChanges, never differences alone, so that a block whose formatting alone changed counts. */
  readonly edited: readonly AnchorId[];
}

/** A located block matches at least this much of its text's start, or all of a shorter text. */
export const STRONG = 16;
/** A text shorter than this is too likely to match elsewhere: such a block takes the page of the block before it. */
export const SHORTEST = 4;

/** Case, spacing, tabs (⇥), line breaks (↵), soft hyphens and compatibility forms (ligatures) differ between a
 * block's match text and a PDF's. */
export const normal = (text: string): string =>
  text
    .normalize("NFKC")
    .toLowerCase()
    .replace(/[\s\u00ad\u200b-\u200d\ufeff⇥↵]+/gu, "");

/** The words a PDF shows: a control reads as its words, and every other token (a note, a picture, a break) goes, so
 * that a match stops where the PDF shows something else. */
export function keyOf(text: string): string {
  let out = flattenControls(text);
  for (let before = ""; before !== out;) {
    before = out;
    out = out.replace(/⟦[^⟦⟧]*⟧/gu, "");
  }
  return normal(out);
}

/** Where the longest start of `key` that occurs at or after `from` first occurs, and its length. */
export function longestStart(
  stream: string,
  key: string,
  from: number,
): { at: number; length: number } | null {
  let lo = 0;
  let hi = key.length;
  while (lo < hi) {
    const mid = Math.ceil((lo + hi) / 2);
    if (stream.indexOf(key.slice(0, mid), from) >= 0) lo = mid;
    else hi = mid - 1;
  }
  return lo === 0 ? null : { at: stream.indexOf(key.slice(0, lo), from), length: lo };
}

/**
 * Each body block's base page, found in body order through the pages' text: a block's page is where its text starts,
 * so a block that starts at the foot of a page and runs onto the next is on the first. A block whose start is not
 * found well enough is left out, and takes the page of the block before it.
 */
function locate(
  pageTexts: readonly (readonly string[])[],
  blocks: readonly PlacedBlock[],
): Map<AnchorId, number> {
  let stream = "";
  const starts: number[] = [];
  for (const lines of pageTexts) {
    starts.push(stream.length);
    stream += normal(lines.join(""));
  }
  const pageAt = (at: number): number => starts.findLastIndex((start) => start <= at) + 1;
  const pages = new Map<AnchorId, number>();
  let cursor = 0;
  for (const block of blocks) {
    const key = keyOf(block.text);
    if (key.length < SHORTEST) continue;
    const found = longestStart(stream, key, cursor);
    if (found === null || found.length < Math.min(STRONG, key.length)) continue;
    pages.set(block.anchor, pageAt(found.at));
    cursor = found.at + found.length;
  }
  return pages;
}

/**
 * The base page of the first edited block in body order, from the base's page texts (one list of lines per page):
 * null with no edited block, when every page is compared. An inserted block, or one whose text is not found, takes the
 * page of the body block before it, in the base or else the draft. A block outside the body (a header, a footer, a
 * note) gives page 1: it shows on every page, or where its reference is.
 */
export function firstEditedPage(
  pageTexts: readonly (readonly string[])[],
  edited: EditedBlocks,
): number | null {
  if (edited.edited.length === 0) return null;
  const body = edited.base.filter((b) => b.scope === "body");
  const pages = locate(pageTexts, body);
  const baseOrder = body.map((b) => b.anchor);
  const draftOrder = edited.draft.filter((b) => b.scope === "body").map((b) => b.anchor);
  const before = (order: readonly AnchorId[], at: number): number => {
    for (let i = at - 1; i >= 0; i--) {
      const page = pages.get(order[i] ?? ("" as AnchorId));
      if (page !== undefined) return page;
    }
    return 1;
  };
  const pageOf = (anchor: AnchorId): number => {
    const located = pages.get(anchor);
    if (located !== undefined) return located;
    if (baseOrder.includes(anchor)) return before(baseOrder, baseOrder.indexOf(anchor));
    if (draftOrder.includes(anchor)) return before(draftOrder, draftOrder.indexOf(anchor));
    return 1;
  };
  return Math.min(...edited.edited.map(pageOf));
}

/** One side's renders: the first, and the second once the first comparison found a difference. */
export type Renders = readonly [RenderedPages] | readonly [RenderedPages, RenderedPages];

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i++) if (a[i] !== b[i]) return false;
  return true;
}

/** The text lines that differ, by their index on the page. */
function lineChanges(base: readonly string[], draft: readonly string[]): LineChange[] {
  const out: LineChange[] = [];
  for (let i = 0; i < Math.max(base.length, draft.length); i++) {
    const b = base[i] ?? null;
    const d = draft[i] ?? null;
    if (b !== d) out.push({ base: b, draft: d });
  }
  return out;
}

/** Words and numbers: a count may stand against punctuation, as in "3/15" or "15.". */
const words = (line: string): string[] => line.match(/\d+|[^\s\d]+/g) ?? [];

/**
 * The page-count rule: a line where the only words that differ are the base's count in the base line and the draft's
 * count in the draft line, word by word, as a NUMPAGES footer ("Page 3 of 15") changes with the count.
 */
function onlyCount(change: LineChange, count: { base: number; draft: number }): boolean {
  if (change.base === null || change.draft === null) return false;
  const b = words(change.base);
  const d = words(change.draft);
  if (b.length !== d.length) return false;
  let differs = false;
  for (const [i, word] of b.entries()) {
    if (word === d[i]) continue;
    if (word !== String(count.base) || d[i] !== String(count.draft)) return false;
    differs = true;
  }
  return differs;
}

/** One render pair's stated pages: those compared whose bytes differ, less those the page-count rule explains. */
function statedPages(
  base: RenderedPages,
  draft: RenderedPages,
  compared: readonly number[],
): ChangedPage[] {
  const count = { base: base.pageCount, draft: draft.pageCount };
  const out: ChangedPage[] = [];
  for (const page of compared) {
    const b = base.pages.find((p) => p.page === page);
    const d = draft.pages.find((p) => p.page === page);
    if (b === undefined || d === undefined || sameBytes(b.png, d.png)) continue;
    const lines = lineChanges(b.lines, d.lines);
    const explained =
      count.base !== count.draft && lines.length > 0 && lines.every((l) => onlyCount(l, count));
    if (!explained) out.push({ page, lines });
  }
  return out;
}

/** The pages before `firstEdited` that both sides drew, or every page both drew when it is null. */
function comparedPages(
  base: RenderedPages,
  draft: RenderedPages,
  firstEdited: number | null,
): number[] {
  const last = Math.min(base.pageCount, draft.pageCount, (firstEdited ?? Infinity) - 1);
  const drawn = new Set(draft.pages.map((p) => p.page));
  return base.pages.map((p) => p.page).filter((page) => page <= last && drawn.has(page));
}

/**
 * Compares a base's page images with a draft's, byte for byte with no hash, before `firstEdited`
 * (firstEditedPage's answer). Render i of one side pairs with render i of the other, and a difference is kept only
 * when every pair shows it; with one pair, any difference leaves the result unconfirmed.
 */
export function comparePages(base: Renders, draft: Renders, firstEdited: number | null): PageDiff {
  const pairs = base.slice(0, draft.length).map((b, i) => ({ b, d: draft[i] ?? b }));
  for (const { b, d } of pairs)
    if (b.engine.image !== d.engine.image || b.engine.rasterizer !== d.engine.rasterizer)
      throw new Error("comparePages: one engine must draw both sides, or every page differs");
  const found = pairs.map(({ b, d }) => {
    const compared = comparedPages(b, d, firstEdited);
    return { b, d, compared, stated: statedPages(b, d, compared) };
  });
  const [first, ...rest] = found;
  if (first === undefined) throw new Error("comparePages: each side needs a render");
  const compared = first.compared.filter((page) => rest.every((r) => r.compared.includes(page)));
  const changed = first.stated.filter(
    (c) => compared.includes(c.page) && rest.every((r) => r.stated.some((s) => s.page === c.page)),
  );
  const counted = found.every(
    (r) => r.b.pageCount === first.b.pageCount && r.d.pageCount === first.d.pageCount,
  );
  const pageCount =
    counted && first.b.pageCount !== first.d.pageCount
      ? { base: first.b.pageCount, draft: first.d.pageCount }
      : null;
  const confirmed = found.length > 1 || (changed.length === 0 && pageCount === null);
  return { pageCount, compared, changed, confirmed };
}
