// A comment on words a pending deletion strikes. Those words show in no text the agent reads, so a quote the
// paragraph's shown text lacks is looked for in the text Reject gives back (kept and deleted words, none inserted): the
// target paragraph's first, then that of each paragraph deleted whole that its line lists (ViewText.gone).
// Word draws no comment whose range holds deleted words only (visible.ts, with Word's own forms).
// So a range on deleted words alone also takes in the kept word before them, else the kept word after, else the first
// word of the paragraph a deleted paragraph merges into. A marker at a deleted word's edge sits inside its deletion, and
// the reference with the range's end: where that is deleted, Accept takes the comment with its mark, as Word does
// (revisions/write/notes.ts), and Reject leaves it on the words it gives back. A range from a kept word before then
// has its end and reference moved directly after the deletion (end-after.ts): Accept leaves it on that word.
import type { ReceiptNote, RefusalReason } from "@agentic-office/contracts";
import type { CommentOp } from "@agentic-office/types";
import { layoutOf, type CharSeg, type Layout, type TextSeg } from "../ops/layout.ts";
import { pickSpan } from "../ops/replace.ts";
import { found, type Context, type Found, type Target } from "../ops/targets.ts";
import type { Named, WPara } from "../wml/index.ts";
import { endMarker, startMarker, type Marker, type PlaceInput } from "./place.ts";

/** One stretch of the Reject text: kept words at their offset in the layout, or a deleted leaf. */
interface Stretch {
  readonly from: number;
  readonly to: number;
  /** The layout offset of `from` for kept words; null for deleted ones. */
  readonly shown: number | null;
  /** The deleted leaf, in Reject text offsets. */
  readonly gone: TextSeg | CharSeg | null;
}

interface Reading {
  readonly para: WPara;
  readonly layout: Layout;
  readonly text: string;
  readonly stretches: readonly Stretch[];
}

/** A comment placed on struck words: its markers, the segments the writer cuts at them, and what was quoted. */
export interface StruckPlan {
  readonly layout: Layout;
  readonly segs: readonly (TextSeg | CharSeg)[];
  readonly markers: readonly Marker[];
  readonly quote: string;
  readonly notes: readonly ReceiptNote[];
}

const ADDING = new Set(["ins", "moveTo"]);

/** The paragraph's text as Reject gives it back, each stretch at its place in the layout. */
function readingOf(para: WPara, layout: Layout): Reading {
  let text = "";
  const stretches: Stretch[] = [];
  const push = (shown: string, at: number | null, gone: Stretch["gone"]): void => {
    stretches.push({ from: text.length, to: text.length + shown.length, shown: at, gone });
    text += shown;
  };
  for (const s of layout.segments) {
    if (s.k === "gone") {
      const leaf = s.leaf;
      if (leaf === undefined || s.text === null || !s.revs.every((r) => r.kind === "del")) continue;
      const at = { from: text.length, to: text.length + s.text.length };
      push(
        s.text,
        null,
        leaf.k === "text" ? { k: "text", ...at, text: s.text, leaf } : { k: "char", ...at, leaf },
      );
      continue;
    }
    if ((s.k === "atom" ? s.revs : s.leaf.revs).some((r) => ADDING.has(r.kind))) continue;
    push(layout.text.slice(s.from, s.to), s.from, null);
  }
  return { para, layout, text, stretches };
}

const keptWordChar = (r: Reading, at: number): boolean =>
  /\S/u.test(r.text[at] ?? "") &&
  r.stretches.some((s) => s.shown !== null && s.from <= at && at < s.to);

/** The start of the last kept word before `at`, or null. */
function wordBefore(r: Reading, at: number): number | null {
  let k = at - 1;
  while (k >= 0 && !keptWordChar(r, k)) k--;
  if (k < 0) return null;
  while (k > 0 && keptWordChar(r, k - 1)) k--;
  return k;
}

/** The end of the first kept word from `at`, or null. */
function wordAfter(r: Reading, at: number): number | null {
  let k = at;
  while (k < r.text.length && !keptWordChar(r, k)) k++;
  if (k >= r.text.length) return null;
  while (k < r.text.length && keptWordChar(r, k)) k++;
  return k;
}

const stretchAt = (r: Reading, at: number, start: boolean): Stretch | undefined =>
  r.stretches.find((s) => (start ? s.from <= at && at < s.to : s.from < at && at <= s.to));

/** The marker before (start) or after Reject offset `at` of reading `r`. */
function markerOf(r: Reading, p: PlaceInput, at: number, start: boolean): Marker | RefusalReason {
  const s = stretchAt(r, at, start);
  const xml = start ? "start" : "end";
  if (s === undefined)
    return { code: "core_fault", guard: "post_write_check", id: "struck comment" };
  if (s.gone !== null)
    return {
      k: "run",
      run: s.gone.leaf.run,
      insert: { at, side: start ? "before" : "after", xml },
    };
  const offset = (s.shown ?? 0) + at - s.from;
  const place = { ...p, layout: r.layout };
  return start ? startMarker(place, offset, xml) : endMarker(place, offset, xml);
}

const goneSegs = (r: Reading): (TextSeg | CharSeg)[] =>
  r.stretches.flatMap((s) => (s.gone === null ? [] : [s.gone]));
const shownSegs = (r: Reading): (TextSeg | CharSeg)[] =>
  r.layout.segments.flatMap((s) => (s.k === "text" || s.k === "char" ? [s] : []));

/** Where the range's start and end go: in the reading that holds the quote, or in the target's for its kept word. */
interface Ends {
  readonly from: { readonly r: Reading; readonly at: number };
  readonly to: { readonly r: Reading; readonly at: number };
  readonly note: ReceiptNote | null;
}

function endsOf(
  t: Target,
  own: Reading,
  r: Reading,
  span: { from: number; to: number },
): Ends | null {
  const at = (x: Reading, k: number) => ({ r: x, at: k });
  let kept = false;
  for (let k = span.from; k < span.to && !kept; k++) kept = keptWordChar(r, k);
  if (kept) return { from: at(r, span.from), to: at(r, span.to), note: null };
  const moved = (words: string, ends: boolean): ReceiptNote => ({
    note: "thread_moved",
    anchor: t.anchor,
    words,
    ...(ends ? { ends: true as const } : {}),
    quote: r.text.slice(span.from, span.to),
  });
  const before = wordBefore(r, span.from);
  if (before !== null)
    return {
      from: at(r, before),
      to: at(r, span.to),
      note: moved(r.text.slice(before, wordAfter(r, before) ?? span.from), false),
    };
  const after = wordAfter(r, span.to);
  if (after !== null) {
    const word = r.text.slice(wordBefore(r, after) ?? span.to, after);
    return { from: at(r, span.from), to: at(r, after), note: moved(word, true) };
  }
  if (r === own) return null;
  // A paragraph deleted whole: its range runs to the first word of the target it merges into, or from the target's
  // last word when it comes after the target, as a row left out after a table's last row does.
  if (r.para.at < own.para.at) {
    const end = wordAfter(own, 0);
    if (end === null) return null;
    const word = own.text.slice(wordBefore(own, end) ?? 0, end);
    return { from: at(r, span.from), to: at(own, end), note: moved(word, true) };
  }
  const start = wordBefore(own, own.text.length);
  if (start === null) return null;
  const word = own.text.slice(start, wordAfter(own, start) ?? own.text.length);
  return { from: at(own, start), to: at(r, span.to), note: moved(word, false) };
}

/**
 * The comment of `op` placed on the words it quotes where a pending deletion strikes them, in the target's paragraph
 * or one deleted whole that its line lists; null when no such text holds them, and the refusal for several.
 */
export function struckSpan(
  c: Context,
  op: Extract<CommentOp, { op: "add_comment" }>,
  t: Target,
  para: WPara,
  place: PlaceInput,
  n: Named,
): Found<StruckPlan> | null {
  const { layout, index } = place;
  const own = readingOf(para, layout);
  const gone = t.block.body.k === "text" ? (t.block.body.gone ?? []) : [];
  const readings = [
    own,
    ...gone.flatMap((g) => {
      const l = g.shapes.length > 0 ? null : layoutOf(g, c.wdoc, (el) => n.name[el] === "w:t");
      return l === null ? [] : [readingOf(g, l)];
    }),
  ];
  for (const r of readings) {
    const picked = pickSpan(op, index, t, r.text);
    if (!picked.ok) {
      if (picked.reason.code === "expected_text_mismatch") continue;
      return picked;
    }
    const { span, notes } = picked.value;
    const ends = endsOf(t, own, r, span);
    if (ends === null) continue;
    const start = markerOf(ends.from.r, place, ends.from.at, true);
    if (!("k" in start)) return { ok: false, reason: start };
    const end = markerOf(ends.to.r, place, ends.to.at, false);
    if (!("k" in end)) return { ok: false, reason: end };
    const used = [...new Set([ends.from.r, ends.to.r])];
    return found({
      layout: ends.to.r.layout,
      segs: used.flatMap((x) => [...goneSegs(x), ...shownSegs(x)]),
      markers: [start, end],
      quote: r.text.slice(span.from, span.to),
      notes: ends.note === null ? notes : [...notes, ends.note],
    });
  }
  return null;
}
