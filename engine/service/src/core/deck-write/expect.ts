// What a write's `expect` must match: words to change, the exact count of occurrences in the paragraph, never across
// letter case; a paragraph to delete, move, relevel or restyle, and a piece, any run of its match text, compared by
// characters after look-alike folding with marks and links taken off and whitespace collapsed, as the Word tools
// read a quote; a piece also its label, its name or its alt text, case-blind. A mismatch lists the deck's
// other units that hold `expect`, and a call reports every mismatch at once.
import type { AnchorCandidate, RefusalReason } from "@agentic-office/contracts";
import { closestMiss, foldMap, sourceSpanOf } from "@agentic-office/contracts/fold";
import { quoteOf } from "@agentic-office/contracts/marks";
import type { AnchorId } from "@agentic-office/types";
import type { BoundDeck } from "../anchors/deck-bind.ts";
import type { PieceModel } from "../pml/index.ts";
import { pieceLabel } from "../pieces/views.ts";
import { plainText } from "../pieces/text.ts";
import { occurrences } from "../projection/span.ts";
import { nameOf, paragraphAnchor, pieceBody, type Unit } from "./units.ts";

/** The signs ↵ and ⇥ read as the break and tab they stand for, which fold as whitespace here. */
const fold = (s: string): string =>
  foldMap(s)
    .folded.replace(/[\s↵⇥]+/gu, " ")
    .trim();
const words = (s: string): number => s.split(" ").filter((w) => w !== "").length;
/** A quote's match text: what a read prints, its marks and links taken off. */
const quoted = (expect: string): string => {
  const q = quoteOf(expect, "expect");
  return q.ok ? q.value : expect;
};

/**
 * A text's line breaks and tabs as the signs ↵ and ⇥ that a read prints and an expect quotes, as Word's text holds
 * them. One character for one, so offsets in the signed text are offsets in the text.
 */
export const signed = (s: string): string => s.replaceAll("\n", "↵").replaceAll("\t", "⇥");

/** Every span of `expect` in the text, after folding unless exact, as offsets in the text. */
export function spansOf(
  text: string,
  expect: string,
  exact: boolean,
): { from: number; to: number }[] {
  const t = signed(text);
  const e = signed(expect);
  if (exact) return occurrences(t, e).map((at) => ({ from: at, to: at + e.length }));
  const map = foldMap(t);
  const want = foldMap(e).folded;
  return occurrences(map.folded, want).map((at) => sourceSpanOf(map, t, at, at + want.length));
}

/** Whether a unit's text holds `expect` as a run of its match text; an empty expect matches an empty text only. */
export function holdsRun(text: string, expect: string): boolean {
  const t = fold(text);
  const e = fold(quoted(expect));
  return e === "" ? t === "" : t.includes(e);
}

/** A label: the whole of it, or a prefix of three words, folded and case-blind. */
export function labelMatch(label: string, expect: string): boolean {
  const l = fold(label).toLowerCase();
  const e = fold(expect)
    .toLowerCase()
    .replace(/^"(.*)"$/u, "$1");
  return l === e || l.replace(/"/gu, "") === e || (words(e) >= 3 && l.startsWith(e));
}

/** The labels a piece answers to: the view's label, its name, its alt text, its first paragraph's words. */
export function pieceLabels(
  bound: BoundDeck,
  u: Extract<Unit, { kind: "piece" | "member" }>,
): string[] {
  const p = u.piece;
  const out = [pieceLabel(p, nameOf(bound, u.slide, p)), p.name];
  if (p.alt !== null && p.alt !== "") out.push(p.alt);
  const summary = p.kept?.summary.match(/'([^']*)'/u)?.[1];
  if (summary !== undefined) out.push(summary);
  const first = firstText(p);
  if (first !== null) out.push(first);
  return out;
}

function firstText(p: PieceModel): string | null {
  const para = p.text?.paragraphs.find((x) => plainText(x).trim() !== "");
  if (para !== undefined) return plainText(para);
  const cell = p.table?.rows[0]?.cells[0]?.text.paragraphs[0];
  if (cell !== undefined) return plainText(cell);
  const child = p.children[0];
  return child === undefined ? null : firstText(child);
}

/** Every paragraph's text of a piece: its own, its table's cells', and its group's members'. */
function texts(p: PieceModel): string[] {
  return [
    ...(p.text?.paragraphs ?? []).map(plainText),
    ...(p.table?.rows ?? []).flatMap((r) =>
      r.cells.flatMap((c) => c.text.paragraphs.map(plainText)),
    ),
    ...p.children.flatMap(texts),
  ];
}

/** A piece's expect: one of its labels whole, or a run of one of its paragraphs. */
export function pieceExpectOk(
  bound: BoundDeck,
  u: Extract<Unit, { kind: "piece" | "member" }>,
  expect: string,
): boolean {
  return (
    pieceLabels(bound, u).some((l) => labelMatch(l, expect)) ||
    texts(u.piece).some((t) => t.trim() !== "" && holdsRun(t, expect))
  );
}

/** The slide number in the draft of a unit, or undefined. */
function slideOf(bound: BoundDeck, anchor: AnchorId): number | undefined {
  const n = bound.nodeOf(anchor);
  const i = n === null ? -1 : bound.deck.slides.findIndex((s) => s.key === n.slide);
  return i < 0 ? undefined : i + 1;
}

/** The other paragraphs of the deck whose text holds `expect`, nearest first, at most five, each with its slide. */
export function elsewhere(bound: BoundDeck, expect: string, not: AnchorId): AnchorCandidate[] {
  const want = fold(quoted(expect));
  if (want === "") return [];
  const out: AnchorCandidate[] = [];
  bound.deck.slides.forEach((slide, index) => {
    const visit = (pieces: readonly PieceModel[], path: readonly number[]): void =>
      pieces.forEach((p, i) => {
        const at = [...path, i];
        const body = pieceBody(bound, slide, index, at, p);
        body?.body.paragraphs.forEach((para, k) => {
          const text = plainText(para);
          const anchor = paragraphAnchor(bound, body, k);
          if (anchor !== not && fold(text).includes(want) && out.length < 5)
            out.push({
              anchor,
              text,
              why: fold(text) === want ? "same_text" : "contains",
              slide: index + 1,
            });
        });
        visit(p.children, at);
      });
    visit(slide.pieces, []);
  });
  return out;
}

export function mismatch(
  bound: BoundDeck,
  anchor: AnchorId,
  expect: string,
  now: string,
): RefusalReason {
  const slide = slideOf(bound, anchor);
  return {
    code: "expected_text_mismatch",
    anchor,
    expect,
    blockText: now,
    closest: closestMiss(now, expect),
    elsewhere: elsewhere(bound, expect, anchor),
    ...(slide === undefined ? {} : { slide }),
  };
}

/**
 * The refusal of a call's items so far, with one more item's: an expect mismatch after the first joins it, so one
 * refusal names every unit whose text does not hold its expect.
 */
export function joined(
  first: RefusalReason | null,
  next: RefusalReason | null,
): RefusalReason | null {
  if (first === null) return next;
  if (next?.code !== "expected_text_mismatch" || first.code !== "expected_text_mismatch")
    return first;
  const one = { anchor: next.anchor, expect: next.expect, blockText: next.blockText };
  return { ...first, others: [...(first.others ?? []), one, ...(next.others ?? [])] };
}

/** Whether a loop over a call's items stops: at a refusal, unless it is an expect mismatch, which looks for the rest. */
export const stops = (r: RefusalReason | null): boolean =>
  r !== null && r.code !== "expected_text_mismatch";

const CONTEXT = 20;

/** The one span of `expect` an edit names in a paragraph, or the refusal. */
export function pickSpan(
  text: string,
  expect: string,
  opts: {
    readonly exact: boolean;
    readonly occurrence: number | undefined;
    readonly anchor: AnchorId;
    readonly index: number;
  },
  bound: BoundDeck,
):
  | { readonly ok: true; readonly span: { from: number; to: number } }
  | { readonly ok: false; readonly reason: RefusalReason } {
  if (expect === "") {
    if (text === "") return { ok: true, span: { from: 0, to: 0 } };
    return {
      ok: false,
      reason: {
        code: "invalid_input",
        issues: [
          {
            path: `ops[${opts.index}].expect`,
            problem: "empty",
            expected: "the text now in the paragraph that you want to change",
            didYouMean: null,
          },
        ],
      },
    };
  }
  const hits = spansOf(text, expect, opts.exact);
  if (hits.length === 0) return { ok: false, reason: mismatch(bound, opts.anchor, expect, text) };
  if (hits.length === 1) return { ok: true, span: hits[0] ?? { from: 0, to: 0 } };
  const hit = opts.occurrence === undefined ? undefined : hits[opts.occurrence - 1];
  if (hit !== undefined) return { ok: true, span: hit };
  return {
    ok: false,
    reason: {
      code: "ambiguous_occurrence",
      anchor: opts.anchor,
      expect,
      matches: hits.map((h, k) => ({
        occurrence: k + 1,
        before: text.slice(Math.max(0, h.from - CONTEXT), h.from),
        match: text.slice(h.from, h.to),
        after: text.slice(h.to, h.to + CONTEXT),
      })),
    },
  };
}
