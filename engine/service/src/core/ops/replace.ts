// replace_text resolved against the draft the batch applies to: the span `expect` names, the word regions that turn
// it into `replace`, and every reason the block cannot take them.
import type { DisplacedOp, FoldNote, ReceiptNote, RefusalReason } from "@agentic-office/contracts";
import {
  closestMiss,
  foldDifferences,
  foldMap,
  sourceSpanOf,
} from "@agentic-office/contracts/fold";
import { dropOf } from "@agentic-office/contracts/marks";
import type { OpId, ReplaceText } from "@agentic-office/types";
import { styleMarksOf } from "../marks/index.ts";
import { present } from "../projection/present.ts";
import { unsafeShape } from "../revisions/read/refusal.ts";
import { occurrences } from "../projection/span.ts";
import type { WPara } from "../wml/index.ts";
import { keptOutOfComments } from "./comment-edges.ts";
import { across, breakProblem, paragraphsAfter, type Joined } from "./breaks.ts";
import {
  applyRegions,
  isAtom,
  PARAGRAPH_BREAK,
  tokenize,
  wordDiff,
  type Region,
  type Rewritable,
} from "./diff.ts";
import { insertionsFit } from "./deleted-fit.ts";
import type { Layout } from "./layout.ts";
import { layoutOf } from "./layout.ts";
import { keptMarksProblem, runsOf, sidesFit } from "./marked.ts";
import { textBeside } from "../constructs/form-facts.ts";
import { copiesOf, type FieldCopy } from "./field-copy.ts";
import { longerQuote } from "./found-once.ts";
import { editProblem } from "./regions.ts";
import { rewritable } from "./rewrite-span.ts";
import {
  closedMove,
  elsewhere,
  found,
  locateTarget,
  noteMark,
  refuse,
  textParagraph,
  type Context,
  type Found,
  type Target,
} from "./targets.ts";
import { markupIn } from "./text.ts";

export interface ReplacePlan {
  readonly k: "replace";
  readonly index: number;
  readonly op: OpId;
  readonly target: Target;
  readonly para: WPara;
  /** With `joined`, the block's and the next paragraph's, a break between them (breaks.ts). */
  readonly layout: Layout;
  readonly regions: readonly Region[];
  readonly folds: readonly FoldNote[];
  readonly notes: readonly ReceiptNote[];
  /** The next paragraph, when expect reaches into it across a paragraph break. */
  readonly joined?: Joined;
  /** The texts of the paragraphs a replacement whose new text holds breaks leaves, the block's first. */
  readonly paragraphs?: readonly string[];
  /** The markup of a copy of each field the replacement adds, by its token (field-copy.ts). */
  readonly copies?: ReadonlyMap<string, FieldCopy>;
}

/** Every span of `expect` in the text, after folding unless exact, as source offsets. */
export function expectSpans(
  text: string,
  expect: string,
  exact: boolean,
): { from: number; to: number }[] {
  if (exact) return occurrences(text, expect).map((at) => ({ from: at, to: at + expect.length }));
  const map = foldMap(text);
  const want = foldMap(expect).folded;
  return occurrences(map.folded, want).map((at) => sourceSpanOf(map, text, at, at + want.length));
}

const CONTEXT = 20;

/** The span an operation's expect names in the text, with the repair note an unneeded occurrence gets. */
export function pickSpan(
  op: Pick<ReplaceText, "expect" | "exact" | "occurrence">,
  index: number,
  t: Target,
  text: string,
): Found<{ span: { from: number; to: number }; notes: ReceiptNote[] }> {
  if (op.expect === "")
    return text === ""
      ? found({ span: { from: 0, to: 0 }, notes: [] })
      : refuse({
          code: "invalid_input",
          issues: [
            {
              path: `ops[${index}].expect`,
              problem: "empty",
              expected: "the text now in the block that you want to change",
              didYouMean: null,
            },
          ],
        });
  const hits = expectSpans(text, op.expect, op.exact === true);
  if (hits.length === 0)
    return refuse({
      code: "expected_text_mismatch",
      anchor: t.anchor,
      expect: op.expect,
      blockText: text,
      closest: closestMiss(text, op.expect),
      elsewhere: elsewhere(t, op.expect),
    });
  const n = op.occurrence;
  if (hits.length === 1) {
    const notes: ReceiptNote[] =
      n === undefined || n === 1
        ? []
        : [
            {
              note: "input_repaired",
              field: `ops[${index}].occurrence`,
              from: String(n),
              to: "",
              rule: "occurrence_unneeded",
            },
          ];
    return found({ span: hits[0] ?? { from: 0, to: 0 }, notes });
  }
  const hit = n === undefined ? undefined : hits[n - 1];
  if (hit !== undefined) return found({ span: hit, notes: [] });
  const first = hits[0] ?? { from: 0, to: 0 };
  const once = longerQuote(text, first, (q) => expectSpans(text, q, op.exact === true).length === 1);
  return refuse({
    code: "ambiguous_occurrence",
    anchor: t.anchor,
    expect: op.expect,
    matches: hits.map((h, k) => ({
      occurrence: k + 1,
      before: text.slice(Math.max(0, h.from - CONTEXT), h.from),
      match: text.slice(h.from, h.to),
      after: text.slice(h.to, h.to + CONTEXT),
    })),
    ...(once === undefined ? {} : { once }),
  });
}

/** True when `given` is `had` with some tokens left out, the rest in their order. */
function keptInOrder(had: readonly string[], given: readonly string[]): boolean {
  let at = 0;
  for (const g of given) {
    while (at < had.length && had[at] !== g) at++;
    if (at === had.length) return false;
    at++;
  }
  return true;
}

/**
 * The atoms of a replacement are the span's, in their order, less any it leaves out, which are deleted as Word deletes
 * them, a note reference with its note on Accept, and more of what `copied` names, each a field's copy or words. A span edge inside
 * a token, a token the span lacks and a reordered token are refused, and so is a note's own number left out (`kept`),
 * which the note needs.
 */
function atomProblem(
  t: Target,
  layout: Layout,
  span: { from: number; to: number },
  replace: string,
  kept: string | null,
  copied: ReadonlySet<string>,
): RefusalReason | null {
  const cut = layout.segments.find(
    (s) =>
      s.k === "atom" &&
      ((span.from > s.from && span.from < s.to) || (span.to > s.from && span.to < s.to)),
  );
  if (cut?.k === "atom")
    return { code: "would_drop_atom", anchor: t.anchor, atoms: [cut.token], how: "missing" };
  const had = layout.segments.flatMap((s) =>
    s.k === "atom" && s.from >= span.from && s.to <= span.to ? [s.token] : [],
  );
  const left = new Map<string, number>();
  for (const a of had) left.set(a, (left.get(a) ?? 0) + 1);
  const given = tokenize(replace).flatMap((x) => {
    if (!isAtom(x.text)) return [];
    const n = left.get(x.text) ?? 0;
    left.set(x.text, n - 1);
    return n <= 0 && copied.has(x.text) ? [] : [x.text];
  });
  const needed = had.filter((a) => a === kept && !given.includes(a));
  if (needed.length > 0)
    return { code: "would_drop_atom", anchor: t.anchor, atoms: needed, how: "missing" };
  if (keptInOrder(had, given)) return null;
  const added = given.filter(
    (a) => given.filter((x) => x === a).length > had.filter((x) => x === a).length,
  );
  return added.length > 0
    ? { code: "would_drop_atom", anchor: t.anchor, atoms: [...new Set(added)], how: "added" }
    : { code: "would_drop_atom", anchor: t.anchor, atoms: given, how: "reordered" };
}

/** The regions must give the span's `replace`, folded unless exact. The guard checks the file against what they
 * declare, so a fault in the diff, written and declared alike, would otherwise pass it. */
function diffFault(
  t: Target,
  text: string,
  span: { from: number; to: number },
  op: ReplaceText,
  regions: readonly Region[],
): RefusalReason | null {
  const want = text.slice(0, span.from) + op.replace + text.slice(span.to);
  const got = applyRegions(text, regions);
  const agree = op.exact === true ? got === want : foldMap(got).folded === foldMap(want).folded;
  return agree
    ? null
    : { code: "core_fault", guard: "effect_mismatch", id: `word diff of {${t.anchor}}` };
}

/** A note's number stays first in it: no region of its first paragraph may start at or before the mark. */
function markProblem(
  t: Target,
  para: WPara,
  layout: Layout,
  regions: readonly Region[],
): RefusalReason | null {
  const mark = noteMark(para);
  const seg = layout.segments.find((s) => s.k === "atom" && s.first === mark?.run);
  if (seg?.k !== "atom" || !regions.some((r) => r.from <= seg.from)) return null;
  return { code: "would_drop_atom", anchor: t.anchor, atoms: [seg.token], how: "reordered" };
}

function reapplies(
  t: Target,
  text: string,
  after: string,
  displaced: readonly DisplacedOp[],
): DisplacedOp | null {
  const fold = (s: string): string => foldMap(s).folded;
  return (
    displaced.find(
      (d) =>
        d.anchor === t.anchor &&
        d.yours !== "" &&
        fold(after).includes(fold(d.yours)) &&
        !fold(text).includes(fold(d.yours)),
    ) ?? null
  );
}

/** The word diff of a span, each region cut into the pieces the agent marked. */
function markedDiff(
  c: Context,
  t: Target,
  para: WPara,
  op: ReplaceText,
  index: number,
  span: { from: number; to: number },
  layout: Layout,
  rewrite: Rewritable | null,
): Found<Region[]> {
  const fit = op.marks === undefined ? null : sidesFit(op.marks);
  const docSpan = layout.text.slice(span.from, span.to);
  const struck = insertionsFit(layout);
  const diff = wordDiff(docSpan, span.from, op.replace, op.exact === true, rewrite, fit, struck);
  if (op.marks === undefined || op.marks.length === 0) return found(diff.regions);
  const inline = t.block.body.k === "text" ? t.block.body.inline : [];
  const drop = dropOf(inline, styleMarksOf(c.wdoc.sheet, para));
  const stays = keptMarksProblem(diff.kept, op.marks, inline, drop, `ops[${index}].replace`);
  if (stays !== null) return refuse(stays);
  return found(
    diff.regions.map((r) => {
      const runs = runsOf(r.text, r.at ?? 0, op.marks, drop);
      return runs === undefined ? r : { ...r, runs };
    }),
  );
}

/** The span in the block, or across a paragraph break into the next paragraph when expect holds one. */
function spanOf(
  c: Context,
  op: ReplaceText,
  index: number,
  t: Target,
  para: WPara,
  own: Layout,
): Found<{ span: Span; notes: ReceiptNote[]; layout: Layout; joined: Joined | null }> {
  const picked = pickSpan(op, index, t, own.text);
  if (picked.ok) return found({ ...picked.value, layout: own, joined: null });
  const next = op.expect.includes(PARAGRAPH_BREAK) ? across(c, t, para, own) : null;
  const again = next === null ? null : pickSpan(op, index, t, next.layout.text);
  if (next === null || again === null || !again.ok) return picked;
  const { span } = again.value;
  if (span.from > own.text.length || span.to <= own.text.length) return picked;
  return found({ ...again.value, layout: next.layout, joined: next.joined });
}

type Span = { from: number; to: number };

/** The block's layout, once its revision markup and the new text pass. */
function ownLayout(
  c: Context,
  op: ReplaceText,
  index: number,
  t: Target,
  para: WPara,
): Found<Layout> {
  const shape = unsafeShape(c.state, t.anchor);
  if (shape !== null) return refuse(shape);
  const markup = markupIn(op.replace, index, `ops[${index}].replace`, true, op.expect, c.literal);
  if (markup !== null) return refuse(markup);
  const n = c.wdoc.stories.find((x) => x.scope === t.block.scope)?.named;
  const layout = layoutOf(para, c.wdoc, (el) => n?.name[el] === "w:t");
  return layout === null
    ? refuse({ code: "core_fault", guard: "post_write_check", id: `layout ${t.anchor}` })
    : found(layout);
}

export function resolveReplace(
  c: Context,
  op: ReplaceText,
  index: number,
  id: OpId,
  displaced: readonly DisplacedOp[],
): Found<ReplacePlan> {
  const located = locateTarget(c, op.anchor);
  if (!located.ok) return located;
  const t = located.value;
  const para = textParagraph(c, t);
  if (!para.ok) return para;
  const own = ownLayout(c, op, index, t, para.value);
  if (!own.ok) return own;
  const picked = spanOf(c, op, index, t, para.value, own.value);
  if (!picked.ok) return picked;
  const { span, notes, layout, joined } = picked.value;
  const mark = noteMark(para.value);
  const kept = mark === undefined ? null : present([mark], c.wdoc).text;
  const after = `${layout.text.slice(0, span.from)}${op.replace}${layout.text.slice(span.to)}`;
  const cell = t.block.body.k === "text" && t.block.body.cell !== null;
  const texts = after.split(PARAGRAPH_BREAK);
  const label = cell ? textBeside(t.story.story.blocks, t.block) : "";
  const spot = { at: para.value.at, cell, texts, before: texts.map(() => label), was: layout.text };
  const made = copiesOf(c, t, op.fields, spot, `ops[${index}].replace`);
  if (!made.ok) return made;
  const copies = made.value;
  const may = new Set([...copies.keys(), ...(op.words ?? [])]);
  const atoms = atomProblem(t, layout, span, op.replace, kept, may);
  if (atoms !== null) return refuse(atoms);
  const docSpan = layout.text.slice(span.from, span.to);
  const regionsBy = (rewrite: Rewritable | null): Found<Region[]> => {
    const diffed = markedDiff(c, t, para.value, op, index, span, layout, rewrite);
    if (!diffed.ok) return diffed;
    const regions = keptOutOfComments(diffed.value, c.wdoc.stories.find((x) => x.scope === t.block.scope)?.named, para.value, layout);
    const fault = diffFault(t, layout.text, span, op, regions);
    if (fault !== null) return refuse(fault);
    if (regions.length === 0) return refuse({ code: "no_change", index, why: "same_text" });
    const problem =
      editProblem(t, layout, regions, may, closedMove(c)) ??
      markProblem(t, para.value, layout, regions) ??
      breakProblem(c, t, para.value, layout, regions, joined, index);
    return problem === null ? found(regions) : refuse(problem);
  };
  // One plan for both modes, so direct mode writes what accepting the tracked changes gives: a rewritten stretch whole
  // where its text is plain (rewrite-span.ts), else word by word.
  const whole = regionsBy(rewritable(c, t, layout, op.marks));
  const planned = whole.ok ? whole : regionsBy(null);
  if (!planned.ok) return planned;
  const regions = planned.value;
  const again = reapplies(t, layout.text, applyRegions(layout.text, regions), displaced);
  if (again !== null)
    return refuse({ code: "reapply_displaced", anchor: t.anchor, displaced: again });
  const folds = op.exact === true ? [] : foldDifferences(docSpan, op.expect);
  const paragraphs = paragraphsAfter(layout.text, regions);
  return found({
    k: "replace",
    index,
    op: id,
    target: t,
    para: para.value,
    layout,
    regions,
    folds,
    notes,
    ...(joined === null ? {} : { joined }),
    ...(paragraphs.length > 1 ? { paragraphs } : {}),
    ...(copies.size === 0 ? {} : { copies }),
  });
}
