// replace_words: a word-level diff inside one paragraph, cell or one-paragraph piece, written into its runs so
// unchanged words keep their runs byte for byte. Atoms (fields, breaks, equations) must stay, in order. With targets
// anchor_or_text the anchor may be left out and the text found once on a slide or in the deck.
import type { RefusalReason } from "@agentic-office/contracts";
import { foldMap } from "@agentic-office/contracts/fold";
import type { AnchorId, OpId, ReplaceWords } from "@agentic-office/types";
import type { ParagraphModel } from "../pml/index.ts";
import { applyRegions, isAtom, tokenize, wordDiff, type Region } from "../ops/diff.ts";
import { keptMarksProblem, runsOf } from "../ops/marked.ts";
import { markupOf } from "./markup.ts";
import { findByText } from "./by-text.ts";
import { chartUnit, planChartWords } from "./chart-words.ts";
import { claimBody } from "./claims.ts";
import { pickSpan } from "./expect.ts";
import { linked, PartLinks, reached } from "./links.ts";
import { lineOf, quote, runMarks, written, type Written } from "./marks.ts";
import { paraText, type Para } from "./para.ts";
import { placed, textBefore, took, type Span } from "./passages.ts";
import { textTarget, type TextTarget } from "./target.ts";
import { unitAt } from "./units.ts";
import { paraKey, type DeckWork } from "./work.ts";
import { rewriteRuns, wordCounts } from "./words.ts";

/** Atoms in the span must be the replacement's, the same tokens in the same order. */
export function atomProblem(
  anchor: AnchorId,
  para: Para,
  span: { from: number; to: number },
  replace: string,
): RefusalReason | null {
  let at = 0;
  const had: string[] = [];
  for (const x of para.items) {
    const from = at;
    at += x.text.length;
    if (x.kind !== "atom" || x.what === "break" || x.text === "") continue;
    const cut = (span.from > from && span.from < at) || (span.to > from && span.to < at);
    if (cut) return { code: "would_drop_atom", anchor, atoms: [x.text], how: "missing" };
    if (from < span.from || at > span.to) continue;
    // Alternate content's words are not editable: a span over them would rewrite what Office reads instead.
    if (!isAtom(x.text))
      return { code: "would_drop_atom", anchor, atoms: [x.text], how: "missing" };
    had.push(x.text);
  }
  const given = tokenize(replace).flatMap((x) => (isAtom(x.text) ? [x.text] : []));
  if (had.join("\u0000") === given.join("\u0000")) return null;
  const sorted = (xs: string[]): string => [...xs].sort().join("\u0000");
  if (sorted(had) === sorted(given))
    return { code: "would_drop_atom", anchor, atoms: had, how: "reordered" };
  const missing = had.filter((a) => !given.includes(a));
  if (missing.length > 0)
    return { code: "would_drop_atom", anchor, atoms: missing, how: "missing" };
  return {
    code: "would_drop_atom",
    anchor,
    atoms: given.filter((a) => !had.includes(a)),
    how: "added",
  };
}

function located(
  w: DeckWork,
  op: ReplaceWords,
  index: number,
):
  | { ok: true; t: TextTarget; occurrence: number | undefined }
  | { ok: false; reason: RefusalReason } {
  if (op.anchor !== null) {
    const t = textTarget(w, op.anchor, {
      expect: op.expect,
      occurrence: op.occurrence,
      exact: op.exact === true,
    });
    return t.ok ? { ok: true, t: t.value.target, occurrence: t.value.occurrence } : t;
  }
  const f = findByText(w, op, index);
  return f.ok ? { ok: true, t: f.target, occurrence: f.occurrence } : f;
}

/** The chart piece an anchor names, or null. */
function chartAt(w: DeckWork, anchor: AnchorId): ReturnType<typeof chartUnit> {
  const u = unitAt(w.bound, anchor);
  return u.ok ? chartUnit(u.value) : null;
}

export function planReplace(
  w: DeckWork,
  op: ReplaceWords,
  index: number,
  id: OpId,
): RefusalReason | null {
  const q = quote(op.expect, `ops[${index}].expect`);
  if (!q.ok) return q.reason;
  const markup = markupOf(w.ctx, op.replace, index, `ops[${index}].replace`, true, op.expect);
  if (markup !== null) return markup;
  const nw = written(w, op.replace, `ops[${index}].replace`, op.expect);
  if (!nw.ok) return nw.reason;
  const chart = op.anchor === null ? null : chartAt(w, op.anchor);
  if (chart !== null) {
    if (nw.value.marks.length > 0 || nw.value.links !== null)
      return {
        code: "invalid_input",
        issues: [
          {
            path: `ops[${index}].replace`,
            problem: "marks or a link in a chart's text",
            expected: "plain words: a chart's text takes the look it has",
            didYouMean: null,
          },
        ],
      };
    return planChartWords(w, chart, { ...op, expect: q.text, replace: nw.value.text }, index, id);
  }
  const found = located(w, { ...op, expect: q.text }, index);
  if (!found.ok) return found.reason;
  const e = { expect: q.text, occurrence: found.occurrence, exact: op.exact === true };
  return paragraphWords(w, found.t, e, nw.value, index, id);
}

/**
 * The first words of a line that has none, given without marks. The line does not show that its own look is bold or
 * underlined, so its words take the rest of that look and are as they were given.
 */
function unmarked(w: DeckWork, t: TextTarget, model: ParagraphModel, text: string, regions: readonly Region[]): Region[] {
  if (text.trim() !== "") return [...regions];
  const { drop } = lineOf(w, t.loc, t.p, model);
  const own = runMarks(w, t.loc, t.p, model, model.runs.length === 0 ? null : 0);
  if (own.every((m) => drop.includes(m))) return [...regions];
  const marks = own.filter((m) => drop.includes(m));
  return regions.map((r) => ({ ...r, runs: [{ text: r.text, marks }] }));
}

/**
 * The word regions of `words` over [from, to) of the paragraph as the batch now holds it, with the runs its marks
 * give; `shift` is how far earlier passages of the same paragraph moved the span from where the line reads it.
 */
function regionsOf(
  w: DeckWork,
  t: TextTarget,
  text: string,
  at: { readonly span: Span; readonly shift: number; readonly exact: boolean },
  words: Written,
  index: number,
): { ok: true; regions: Region[] } | { ok: false; reason: RefusalReason } {
  const { span, shift } = at;
  const diff = wordDiff(text.slice(span.from, span.to), span.from, words.text, at.exact);
  const model = t.loc.body.paragraphs[t.p];
  if (model === undefined) return { ok: true, regions: diff.regions };
  if (words.marks.length === 0) return { ok: true, regions: at.exact ? unmarked(w, t, model, text, diff.regions) : diff.regions };
  const line = lineOf(w, t.loc, t.p, model);
  const kept = diff.kept.map((k) => ({ ...k, doc: k.doc - shift }));
  const path = `ops[${index}].replace`;
  // A mark every word of the line has unprinted asks for nothing where the new text writes it.
  const marks = words.marks.map((s) => ({ ...s, marks: s.marks.filter((m) => !line.drop.includes(m)) }));
  const stays = keptMarksProblem(kept, marks, line.inline, line.drop, path);
  if (stays !== null) return { ok: false, reason: stays };
  const regions = diff.regions.map((r) => {
    const runs = runsOf(r.text, r.at ?? 0, marks, line.drop);
    return runs === undefined ? r : { ...r, runs };
  });
  return { ok: true, regions };
}

/** replace_words on one paragraph: its passage found in the text before the batch, written where it stands now. */
function paragraphWords(
  w: DeckWork,
  t: TextTarget,
  e: { readonly expect: string; readonly occurrence: number | undefined; readonly exact: boolean },
  words: Written,
  index: number,
  id: OpId,
): RefusalReason | null {
  const body = claimBody(w, t.loc, index, t.anchor);
  if (body !== null) return body;
  const key = paraKey(t.loc, t.p);
  const slot = w.body(t.loc).at(t.p);
  const text = paraText(slot.para);
  const before = textBefore(w, key, text);
  const opts = { exact: e.exact, occurrence: e.occurrence, anchor: t.anchor, index };
  const picked = pickSpan(before, e.expect, opts, w.bound);
  if (!picked.ok) return picked.reason;
  const at = placed(w, { key, kind: "words", anchor: t.anchor }, picked.span, index);
  if (!at.ok) return at.reason;
  const span = at.span;
  const atoms = atomProblem(t.anchor, slot.para, span, words.text);
  if (atoms !== null) return atoms;
  const model = t.loc.body.paragraphs[t.p];
  if (model === undefined)
    return { code: "core_fault", guard: "post_write_check", id: `paragraph of {${t.anchor}}` };
  const shift = span.from - picked.span.from;
  const r = regionsOf(w, t, text, { span, shift, exact: e.exact }, words, index);
  if (!r.ok) return r.reason;
  const want = text.slice(0, span.from) + words.text + text.slice(span.to);
  const after = applyRegions(text, r.regions);
  const agree = e.exact ? after === want : foldMap(after).folded === foldMap(want).folded;
  if (!agree)
    return { code: "core_fault", guard: "effect_mismatch", id: `word diff of {${t.anchor}}` };
  const end = after.length - (text.length - span.to);
  const given = words.links;
  if (given !== null && given.length > 0 && end - span.from !== words.text.length)
    return {
      code: "invalid_input",
      issues: [
        {
          path: `ops[${index}].replace`,
          problem: "a link on words spelled otherwise than the document's",
          expected: "the words you keep as the line shows them, character for character",
          didYouMean: null,
        },
      ],
    };
  const worded = rewriteRuns(slot.para, r.regions, (run) => runMarks(w, t.loc, t.p, model, run));
  const here = (given ?? []).map((l) => ({ ...l, from: l.from + span.from, to: l.to + span.from }));
  const next =
    given === null
      ? worded
      : linked(new PartLinks(w, t.loc.part), worded, { from: span.from, to: end }, here);
  if (next === slot.para) return { code: "no_change", index, why: "same_text" };
  w.body(t.loc).write(slot, next, id);
  took(w, key, "words", before, { ...picked.span, op: index, words: after.slice(span.from, end) });
  w.facts.words.push({
    op: id,
    anchor: t.anchor,
    before: text,
    after,
    landed: wordCounts(text, r.regions),
  });
  const links = given?.flatMap((l) => reached(w, l.target));
  w.declare({
    op: id,
    anchor: t.anchor,
    kind: t.kind,
    text: after,
    box: null,
    ...(links === undefined ? {} : { links }),
  });
  return null;
}
