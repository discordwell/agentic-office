// pdf_find's text queries: matches in each block's text in reading order, look-alikes folded and case ignored unless
// asked, each with its occurrence on its page and its line cut to the words around it. Both arms search the same
// text; a hit names an anchor its arm prints, so in fb a match in lines the form area folded names the form area and
// the fields they label. Hidden text is in no block: a `hidden` query reads the page's invisible, white and off-page
// lines instead.
import type { PdfFindHit, PdfViewSwitches } from "@agentic-office/contracts";
import { foldMap } from "@agentic-office/contracts/fold";
import type { AnchorId, Rect } from "@agentic-office/types";
import type { PageModel, PdfModel, TextBlock, TextLine } from "../read/index.ts";
import { foldOf, type PageFold } from "./fold.ts";
import { lineText, pageHeight } from "./pages.ts";

type TextHit = Extract<PdfFindHit, { hit: "text" }>;
/** Characters of context kept on each side of a match (inferred: about a dozen words in all). */
const CONTEXT = 45;

/** Every start and end, in `text`, of `query`, after folding and, unless matchCase, without case. */
export function matchesIn(
  text: string,
  query: string,
  matchCase: boolean,
): { from: number; to: number }[] {
  const map = foldMap(text);
  const q = foldMap(query).folded;
  const lower = (s: string): string => (matchCase ? s : s.toLowerCase());
  const hay = lower(map.folded);
  const needle = lower(q);
  // A case change that alters a text's length would lose the map back to the page: match it with case kept.
  const [h, n] = hay.length === map.folded.length ? [hay, needle] : [map.folded, q];
  if (n === "") return [];
  const out: { from: number; to: number }[] = [];
  for (let at = h.indexOf(n); at !== -1; at = h.indexOf(n, at + n.length)) {
    const from = map.source[at] ?? 0;
    const last = map.source[at + n.length - 1] ?? from;
    out.push({ from, to: last + 1 });
  }
  return out;
}

/** The words around a match, cut at word edges with "…", and the match's place in them. */
export function context(
  text: string,
  m: { from: number; to: number },
): { line: string; match: { from: number; to: number } } {
  let start = Math.max(0, m.from - CONTEXT);
  if (start > 0) {
    const space = text.indexOf(" ", start);
    if (space !== -1 && space < m.from) start = space + 1;
  }
  let end = Math.min(text.length, m.to + CONTEXT);
  if (end < text.length) {
    const space = text.lastIndexOf(" ", end);
    if (space > m.to) end = space;
  }
  const head = start > 0 ? "…" : "";
  const tail = end < text.length ? "…" : "";
  const line = `${head}${text.slice(start, end)}${tail}`;
  return { line, match: { from: m.from - start + head.length, to: m.to - start + head.length } };
}

/** How an arm names the places on a page: fb by the form area for what it folded, plain by each block. */
interface Namer {
  readonly page: PageModel;
  readonly fold: PageFold | null;
  /** The anchor its arm prints for a block: the form area for a block fb folded whole. */
  readonly block: (b: TextBlock) => AnchorId;
}

function namerOf(model: PdfModel, pageIndex: number, arm: PdfViewSwitches): Namer | null {
  const page = model.pages[pageIndex];
  if (page === undefined) return null;
  const area = page.formArea;
  const fold = arm.view === "fb" && area !== null ? foldOf(model, pageIndex) : null;
  return {
    page,
    fold,
    block: (b) =>
      fold !== null && area !== null && b.lines.every((i) => fold.lines.has(i)) ? area : b.anchor,
  };
}

/** Where a match in a block's text stands: the block, or in fb the form area when it lies in folded lines only. */
function placeOfMatch(
  n: Namer,
  b: TextBlock,
  m: { from: number; to: number },
): { block: AnchorId; labels: readonly AnchorId[] } {
  const area = n.page.formArea;
  if (n.fold === null || area === null) return { block: b.anchor, labels: [] };
  // A block's text is its lines' texts joined by one space (TextLine.text), so each line's span is known.
  let at = 0;
  const hit: number[] = [];
  for (const i of b.lines) {
    const t = n.page.lines[i]?.text ?? "";
    if (t === "") continue;
    if (at < m.to && m.from < at + t.length) hit.push(i);
    at += t.length + 1;
  }
  const fold = n.fold;
  if (hit.length === 0 || !hit.every((i) => fold.lines.has(i)))
    return { block: b.anchor, labels: [] };
  return { block: area, labels: [...new Set(hit.flatMap((i) => fold.lines.get(i) ?? []))] };
}

/** The seen lines no block holds (the block reader leaves some form lines out), each named by its nearest block. */
function looseLines(
  model: PdfModel,
  n: Namer,
  pageIndex: number,
): { block: AnchorId; text: string }[] {
  const held = new Set(n.page.blocks.flatMap((b) => b.lines));
  const facts = factsOn(model, pageIndex);
  return n.page.lines.flatMap((l, i) => {
    const block = nearest(n, l.rect);
    const text = lineText(l);
    return held.has(i) || block === null || text === "" || unseenLine(l, n.page, facts)
      ? []
      : [{ block, text }];
  });
}

export function textHits(
  model: PdfModel,
  pageIndex: number,
  query: string,
  matchCase: boolean,
  arm: PdfViewSwitches,
): TextHit[] {
  const n = namerOf(model, pageIndex, arm);
  if (n === null) return [];
  const covered = factsOn(model, pageIndex).has("covered_text");
  const found = [
    ...n.page.blocks.flatMap((b) =>
      matchesIn(b.text, query, matchCase).map((m) => ({
        ...placeOfMatch(n, b, m),
        text: b.text,
        m,
      })),
    ),
    ...looseLines(model, n, pageIndex).flatMap((u) =>
      matchesIn(u.text, query, matchCase).map((m) => ({
        block: u.block,
        labels: [],
        text: u.text,
        m,
      })),
    ),
  ];
  return found.map((f, i) => ({
    hit: "text",
    page: pageIndex + 1,
    block: f.block,
    occurrence: i + 1,
    of: found.length,
    ...context(f.text, f.m),
    labels: f.labels,
    covered,
  }));
}

const outside = (r: Rect, page: PageModel): boolean => {
  const [x0, y0, x1, y1] = page.boxes.crop;
  const w = page.rotate % 180 === 0 ? Math.abs(x1 - x0) : Math.abs(y1 - y0);
  return r.x1 < 0 || r.bottom < 0 || r.x0 > w || r.top > pageHeight(page);
};
const WHITE = /^#(?:f[c-f]){3}$/iu;

/**
 * Whether a line is text no person sees, on a page whose hidden facts count such text: invisible with no scan
 * under it, white, or off the page.
 */
function unseenLine(l: TextLine, page: PageModel, facts: ReadonlySet<string>): boolean {
  if (l.invisible) return facts.has("invisible_text");
  if (facts.has("white_text") && l.spans.every((s) => WHITE.test(s.color))) return true;
  return facts.has("text_outside_crop") && outside(l.rect, page);
}

/** The block nearest a line, as its arm names it, which names where a hidden line sits; null with no block. */
function nearest(n: Namer, r: Rect): AnchorId | null {
  let best: { anchor: AnchorId; d: number } | null = null;
  for (const b of n.page.blocks) {
    const d = Math.abs(b.rect.top - r.top);
    if (best === null || d < best.d) best = { anchor: n.block(b), d };
  }
  return best?.anchor ?? null;
}

/** The hidden-text facts core/pdf/read counted on a page. */
const factsOn = (model: PdfModel, pageIndex: number): Set<string> =>
  new Set(model.hidden.flatMap((h) => ("page" in h && h.page === pageIndex + 1 ? [h.fact] : [])));

/**
 * Text no person sees on a page: each unseen line whole, and each run of words a box or image covers, in its
 * line.
 */
export function hiddenHits(model: PdfModel, pageIndex: number, arm: PdfViewSwitches): TextHit[] {
  const n = namerOf(model, pageIndex, arm);
  if (n === null) return [];
  const facts = factsOn(model, pageIndex);
  const found = n.page.lines.flatMap((l) => {
    const block = nearest(n, l.rect);
    if (block === null || l.text === "") return [];
    const covered = l.covered.map((c) => ({ block, text: l.text, match: c, covered: true }));
    if (covered.length > 0) return covered;
    const text = lineText(l);
    return text === "" || !unseenLine(l, n.page, facts)
      ? []
      : [{ block, text, match: { from: 0, to: text.length }, covered: false }];
  });
  return found.map((f, i) => ({
    hit: "text",
    page: pageIndex + 1,
    block: f.block,
    occurrence: i + 1,
    of: found.length,
    line: f.text,
    match: f.match,
    labels: [],
    covered: f.covered || facts.has("covered_text"),
  }));
}
