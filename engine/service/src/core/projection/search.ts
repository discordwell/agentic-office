// search: every story a reader sees, or one heading's section, never a window. Hits count occurrences as
// doc.edit resolves them, so "#2 of 3" names the span that occurrence 2 edits: both fold with the contracts' one
// table (./fold). A match never spans two blocks or cuts an atom. The opaque units whose text v1 cannot read are
// counted in notSearched.
import type {
  ConstructId,
  DocState,
  SearchHit,
  SearchOutput,
  SearchQuery,
  TextBlock,
  ViewContext,
} from "@agentic-office/contracts";
import { foldMap, sourceSpanOf } from "@agentic-office/contracts/fold";
import { lineSlice } from "@agentic-office/contracts/marks";
import type { AnchorId } from "@agentic-office/types";
import { bindAnchors, type BoundStory } from "../anchors/bind.ts";
import { listedUnder, rootOf } from "../comments/threads.ts";
import { showsMarks } from "../marks/index.ts";
import { textBlockOf } from "./blocks.ts";
import { UNSEARCHED } from "./coverage.ts";
import { headerOf, locate, sectionEnd } from "./project.ts";
import { atomSpans, cutsAtom, occurrences, type Span } from "./span.ts";
import { viewParts } from "./policy.ts";
import type { WDoc } from "../wml/index.ts";
import type { ViewBlock } from "./model.ts";
import { viewOf } from "./view.ts";

/** Characters of context on each side of a match. */
const CONTEXT = 20;
const UNIT_ORDER = ["textbox", "drawing.floating", "control.block"] as const;

/** A text folded by the contracts' table, with its original, so a match in the folded text maps back. */
export interface Folded {
  readonly text: string;
  readonly original: string;
  /** For each folded UTF-16 unit, the offset of the source character it came from. */
  readonly source: readonly number[];
}

export function foldText(text: string): Folded {
  const map = foldMap(text);
  return { text: map.folded, original: text, source: map.source };
}

/** The source span of the folded span from..to. */
export function sourceSpan(
  f: Folded,
  from: number,
  to: number,
): { readonly from: number; readonly to: number } {
  return sourceSpanOf({ folded: f.text, source: f.source }, f.original, from, to);
}

/** The folded offset of a source offset: how many folded units come from the characters before it. */
function foldedOffset(f: Folded, from: number): number {
  let lo = 0;
  let hi = f.source.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if ((f.source[mid] ?? from) < from) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

interface Found {
  readonly span: Span;
  readonly occurrence: number;
  readonly of: number;
  readonly folded: boolean;
}

/** Lower case that keeps every UTF-16 offset where it was. */
function lowerKeep(text: string): string {
  let out = "";
  for (const c of text) {
    const l = c.toLowerCase();
    out += l.length === c.length ? l : c;
  }
  return out;
}

function normalize(text: string, exact: boolean, ignoreCase: boolean): Folded {
  const f: Folded = exact
    ? { text, original: text, source: Array.from({ length: text.length }, (_, i) => i) }
    : foldText(text);
  return ignoreCase ? { ...f, text: lowerKeep(f.text) } : f;
}

/**
 * Numbers a hit as doc.edit finds its shown text: among that text's occurrences in the block, folded unless
 * exact, in the block's own letter case. A match of invisible characters alone folds to nothing, so it counts
 * exact.
 */
function editCounter(
  text: string,
  exact: boolean,
): (span: Span) => Pick<Found, "occurrence" | "of"> {
  const folded = foldText(text);
  return (span) => {
    const shown = text.slice(span.from, span.to);
    const needle = foldMap(shown).folded;
    const plain = exact || needle === "";
    const starts = plain ? occurrences(text, shown) : occurrences(folded.text, needle);
    const at = plain ? span.from : foldedOffset(folded, span.from);
    return { occurrence: starts.indexOf(at) + 1, of: starts.length };
  };
}

function textMatches(text: string, q: SearchQuery & { readonly text: string }): Found[] {
  const exact = q.exact === true;
  const ci = q.ignoreCase === true;
  const hay = normalize(text, exact, ci);
  const needle = normalize(q.text, exact, ci).text;
  const given = ci ? lowerKeep(q.text) : q.text;
  const count = editCounter(text, exact);
  return occurrences(hay.text, needle).map((at) => {
    const span = sourceSpan(hay, at, at + needle.length);
    const shown = text.slice(span.from, span.to);
    return { span, ...count(span), folded: (ci ? lowerKeep(shown) : shown) !== given };
  });
}

/** A regex hit is sent to doc.edit without exact, so it is numbered in the folded text. */
function regexMatches(text: string, pattern: RegExp): Found[] {
  const out: Found[] = [];
  const count = editCounter(text, false);
  pattern.lastIndex = 0;
  for (let m = pattern.exec(text); m !== null; m = pattern.exec(text)) {
    if (m[0] === "") {
      pattern.lastIndex += 1;
      continue;
    }
    const span = { from: m.index, to: m.index + m[0].length };
    out.push({ span, ...count(span), folded: false });
  }
  return out;
}

type Matcher = (block: TextBlock) => Found[];

function matcherOf(q: SearchQuery): Matcher {
  if (q.text !== undefined) {
    const query = { ...q, text: q.text };
    return (b) => textMatches(b.text, query);
  }
  if (q.regex !== undefined) {
    // An invalid pattern throws SyntaxError, which the handler refuses as invalid_input. Zero hits would say absent.
    const pattern = new RegExp(q.regex, q.ignoreCase === true ? "giu" : "gu");
    return (b) => regexMatches(b.text, pattern);
  }
  const style = (q.style ?? "").toLowerCase();
  return (b) =>
    q.style !== undefined && b.style.toLowerCase() === style
      ? [{ span: { from: 0, to: b.text.length }, occurrence: 1, of: 1, folded: false }]
      : [];
}

/** Where the context beside a match starts and ends: cut at a word, never inside an atom. */
function context(text: string, atoms: readonly Span[], span: Span): Span {
  let from = Math.max(0, span.from - CONTEXT);
  let to = Math.min(text.length, span.to + CONTEXT);
  for (const a of atoms) {
    if (from > a.from && from < a.to) from = a.from;
    if (to > a.from && to < a.to) to = a.to;
  }
  if (from > 0 && text.charAt(from - 1) !== " ") {
    const space = text.indexOf(" ", from);
    if (space !== -1 && space < span.from) from = space + 1;
  }
  if (to < text.length && text.charAt(to) !== " ") {
    const space = text.lastIndexOf(" ", to);
    if (space > span.to) to = space;
  }
  return { from, to };
}

/** The context and the match, as `cut` gives each piece of the block's text; "…" where the context was cut. */
function pieces(
  b: TextBlock,
  cut: Span,
  span: Span,
  slice: (from: number, to: number) => string,
): { before: string; match: string; after: string } {
  return {
    before: `${cut.from > 0 ? "…" : ""}${slice(cut.from, span.from)}`,
    match: slice(span.from, span.to),
    after: `${slice(span.to, cut.to)}${cut.to < b.text.length ? "…" : ""}`,
  };
}

interface Scope {
  readonly story: BoundStory;
  readonly from: number;
  readonly to: number;
}

/** A cell's text: its own paragraphs', or the cell's whose vertical merge it continues. */
function cellText(blocks: readonly ViewBlock[], row: number, k: number): string {
  const r = blocks[row]?.body;
  if (r?.k !== "row") return "";
  const own = (r.cells[k] ?? [])
    .map((i) => {
      const b = blocks[i]?.body;
      return b?.k === "text" ? b.text : "";
    })
    .join(" ")
    .trim();
  const cell = blocks[r.grid[k] ?? -1]?.body;
  if (own !== "" || cell?.k !== "cell" || cell.continues === null) return own;
  const above = blocks[cell.continues]?.body;
  if (above?.k !== "cell") return own;
  const up = blocks[above.row]?.body;
  return up?.k === "row" ? cellText(blocks, above.row, up.grid.indexOf(cell.continues)) : own;
}

/** A hit in a comment names its author and the block its thread is listed under. */
function commentOf(
  wdoc: WDoc,
  listed: () => ReadonlyMap<string, AnchorId>,
  b: ViewBlock,
): { readonly comment?: NonNullable<SearchHit["comment"]> } {
  if (b.scope !== "cmt" || b.source.k !== "p") return {};
  const at = b.source.para.at;
  const own = [...wdoc.comments.values()].find((c) => c.blocks.some((p) => p.at === at));
  if (own === undefined) return {};
  const on = listed().get(rootOf(wdoc, own.id)) ?? null;
  return { comment: { author: own.author, reply: own.replyTo !== null, on } };
}

/** A hit in a table names its row by its first cell and its column by the header row's cell. */
function namesOf(
  blocks: readonly ViewBlock[],
  rows: (table: number) => readonly number[],
  at: { readonly table: number; readonly row: number; readonly column: number },
): NonNullable<SearchHit["names"]> {
  const all = rows(at.table);
  const row = all[at.row - 1] ?? -1;
  const head = all[0] ?? -1;
  const h = blocks[head]?.body;
  const k =
    h?.k !== "row" || !h.header
      ? -1
      : h.grid.findIndex((g) => {
          const c = blocks[g]?.body;
          return c?.k === "cell" && c.column <= at.column && at.column < c.column + c.span;
        });
  return { row: cellText(blocks, row, 0), column: k < 0 ? "" : cellText(blocks, head, k) };
}

export function search(
  state: DocState,
  query: SearchQuery,
  opts: { readonly within?: AnchorId; readonly limit: number },
  view: ViewContext,
): SearchOutput {
  const bound = bindAnchors(viewOf(state.doc), state.anchors);
  const wdoc = bound.view.wdoc;
  let scopes: Scope[] = bound.stories.map((story) => ({
    story,
    from: 0,
    to: story.story.blocks.length,
  }));
  if (opts.within !== undefined) {
    const h = locate(bound, opts.within);
    scopes = [{ story: h.story, from: h.block, to: sectionEnd(h.story, h.block) }];
  }
  const match = matcherOf(query);
  const marks = showsMarks(view);
  const tables = new Map<string, number[]>();
  const hits: SearchHit[] = [];
  const blocks = new Map<AnchorId, TextBlock>();
  const units = new Map<ConstructId, number>();
  let threads: ReadonlyMap<string, AnchorId> | null = null;
  const listed = (): ReadonlyMap<string, AnchorId> => (threads ??= listedUnder(bound));
  for (const { story, from, to } of scopes) {
    for (let i = from; i < to; i++) {
      const b = story.story.blocks[i];
      if (b === undefined) continue;
      if (b.body.k === "opaque" && UNSEARCHED.has(b.body.construct))
        units.set(b.body.construct, (units.get(b.body.construct) ?? 0) + 1);
      if (b.body.k !== "text") continue;
      const block = textBlockOf(story, i, wdoc, view.viewer, viewParts(view), marks);
      const atoms = atomSpans(block.inline);
      const all = story.story.blocks;
      const rows = (table: number): number[] => {
        const key = `${story.story.scope}|${table}`;
        const known =
          tables.get(key) ??
          all.flatMap((x, j) => (x.body.k === "row" && x.body.table === table ? [j] : []));
        tables.set(key, known);
        return known;
      };
      const names = b.body.cell === null ? {} : { names: namesOf(all, rows, b.body.cell) };
      const comment = commentOf(wdoc, listed, b);
      for (const f of match(block)) {
        if (cutsAtom(atoms, f.span)) continue;
        const cut = context(block.text, atoms, f.span);
        if (hits.length < opts.limit) blocks.set(block.anchor, block);
        const plain = pieces(block, cut, f.span, (a, z) => block.text.slice(a, z));
        const marked = pieces(block, cut, f.span, (a, z) => lineSlice(block, a, z));
        hits.push({
          anchor: block.anchor,
          scope: block.scope,
          place: block.place,
          occurrence: f.occurrence,
          of: f.of,
          ...plain,
          ...(marks ? { marked } : {}),
          folded: f.folded,
          editable: block.editable,
          ...(story.story.shows === undefined ? {} : { shows: story.story.shows }),
          ...names,
          ...comment,
        });
      }
    }
  }
  const notSearched = UNIT_ORDER.flatMap((construct) => {
    const count = units.get(construct) ?? 0;
    return count === 0 ? [] : [{ construct, count }];
  });
  return {
    header: headerOf(view),
    query,
    within: opts.within ?? null,
    searched: "whole_document",
    notSearched,
    total: hits.length,
    hits: hits.slice(0, Math.max(0, opts.limit)),
    blocks: [...blocks.values()],
    complete: hits.length <= opts.limit,
    // The session fills these, one per shown block: a SourceAnchor names the file version, which the core lacks.
    sources: [],
  };
}
