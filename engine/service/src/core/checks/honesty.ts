// The honesty check: rejecting the turn's own revisions gives the base with the turn's review decisions applied,
// in text and in the properties, rows, cells and sections of every story; accepting them gives the texts the receipts
// declared; and every other author's revision the turn did not decide is unchanged, while each it decided is gone.
// Every revision kind is decided, so the check is silent for none. In tracked mode a change the turn left untracked
// fails reject_differs. In either mode every new revision carries the turn's stamp (wrong_author): undo finds a turn's
// revisions by it after an outside save renumbers their ids. A session that counts its earlier turns' changes as its
// own (TurnStamp.earlier) may write over them, so those are rejected on both sides: the base's, after its decisions,
// and the draft's, with the turn's own.
import type {
  CheckContext,
  CheckResult,
  CheckStatement,
  DocState,
  ReviewDecision,
} from "@agentic-office/contracts";
import { ownStamp, type AnchorId, type RevisionKey } from "@agentic-office/types";
import { blockIndex } from "../revisions/registry/blocks.ts";
import { newRevisions, revisionsOf, stillAs } from "../revisions/registry/index.ts";
import { decideAll, decideRevisions } from "../revisions/write/index.ts";
import { bindAnchors, type BoundStory } from "../anchors/bind.ts";
import { keptInPlace } from "../kept.ts";
import { withRefsDecided } from "../ops/refs.ts";
import type { ViewBlock } from "../projection/model.ts";
import { viewOf } from "../projection/view.ts";
import { byAnchor, keyedStories, noteKeys, shownStories, type Shown } from "./blocks.ts";
import { constructStatements } from "./constructs.ts";
import { commentFacts, struckMarks, type CommentFact } from "../comments/threads.ts";
import { rangesPastStruck } from "../comments/visible.ts";
import { commentStatements, rootIn } from "./comments.ts";
import { lessKeep } from "./kept.ts";
import { printsBeside, storyPieces, type Print } from "./structure.ts";
import { mainDocumentPart, relationshipsOf } from "../opc/index.ts";
import { attr, placesOf, readDocument, relTypeIs, type Revision } from "../wml/index.ts";

/**
 * The first block of each story where the two drafts' texts part, and the stories where they do. A story is paired
 * by its first block's anchor, which a header or footer keeps when a copy renumbers it (anchors/inherit.ts).
 */
function firstDifferences(
  base: readonly (readonly Shown[])[],
  got: readonly (readonly Shown[])[],
): { statements: CheckStatement[]; stories: Set<string> } {
  const statements: CheckStatement[] = [];
  const stories = new Set<string>();
  base.forEach((story, s) => {
    const holds = (g: readonly Shown[] | undefined): boolean => g?.some((x) => x.anchor === story[0]?.anchor) === true;
    // One story holds the anchor, mostly the one at the same place.
    const other =
      (holds(got[s]) ? got[s] : got.find(holds)) ??
      got.find((g) => g[0]?.scope === story[0]?.scope) ??
      got[s] ??
      [];
    const n = Math.max(story.length, other.length);
    for (let i = 0; i < n; i++) {
      const b = story[i];
      const g = other[i];
      if (b === g || b?.text === g?.text) continue;
      const anchor = b?.anchor ?? g?.anchor;
      stories.add(b?.scope ?? g?.scope ?? "");
      if (anchor !== undefined)
        statements.push({
          kind: "honesty.reject_differs",
          anchor,
          base: b?.text ?? "",
          got: g?.text ?? "",
        });
      return;
    }
  });
  return { statements, stories };
}

const SHOWN = 160;
const cut = (s: string): string => (s.length > SHOWN ? `${s.slice(0, SHOWN)}…` : s);

/**
 * The first print where two drafts of a story part, as a statement. A paragraph the engine's keep wrote (`engine`) is
 * compared without its keep with next, which the engine's rule decides and no revision records.
 */
function firstPrintDifference(
  prints: Iterable<readonly [Print | undefined, Print | undefined]>,
  anchorOf: (p: Print) => AnchorId | null,
  engine: ReadonlySet<AnchorId>,
): CheckStatement | null {
  const ruled = (w: Print | undefined): boolean => {
    const a = w?.what === "paragraph" ? anchorOf(w) : null;
    return a !== null && engine.has(a);
  };
  for (const [w, h] of prints) {
    if (w?.what === h?.what && w?.text === h?.text) continue;
    if (w?.what === h?.what && ruled(w) && lessKeep(w?.text ?? "") === lessKeep(h?.text ?? ""))
      continue;
    return {
      kind: "honesty.properties_differ",
      anchor: w === undefined ? null : anchorOf(w),
      what: w?.what ?? h?.what ?? "paragraph",
      base: cut(w?.text ?? ""),
      got: cut(h?.text ?? ""),
    };
  }
  return null;
}

/** Each story whose text did not already differ, but comments: where the two drafts' structures first part. */
function structureDifferences(
  expected: DocState,
  got: DocState,
  skip: ReadonlySet<string>,
  fresh: ReadonlySet<string>,
  engine: ReadonlySet<AnchorId>,
): CheckStatement[] {
  const have = storyPieces(got, fresh, "links and controls");
  return storyPieces(expected, fresh, "links and controls").flatMap((story) => {
    if (skip.has(story.scope) || story.scope === "cmt") return [];
    const other = have.find((h) => h.part === story.part);
    const anchorOf = (p: Print): AnchorId | null => blockIndex(bindAnchors(viewOf(expected.doc), expected.anchors)).anchorAt(story.part, p.at);
    const d = firstPrintDifference(printsBeside(story, other), anchorOf, engine);
    return d === null ? [] : [d];
  });
}

/**
 * The base with the turn's decisions applied as the review ops made them, all accepted ones before the rejected ones,
 * and the numbers that follow them. A merge's words go up where they did when it was accepted: the same save may have
 * struck them, or taken their row out.
 */
export function withDecisions(base: DocState, { decisions, stamp }: Pick<CheckContext, "decisions" | "stamp">): DocState {
  const [first] = decisions;
  if (first === undefined) return base;
  const keysOf = (choice: ReviewDecision["choice"]): RevisionKey[] =>
    decisions.flatMap((d) => (d.choice === choice ? [d.key] : []));
  const raised = new Set(decisions.flatMap((d) => (d.raised === undefined ? [] : [d.key])));
  const accepted = keysOf("accept");
  const r = decideAll(base, [["accept", accepted], ["reject", keysOf("reject")]], (merge) => raised.has(merge));
  return r.ok ? (withRefsDecided(base, r.state, accepted, { stamp }, first.op)?.state ?? r.state) : base;
}

/** The changes of the session's earlier own turns that a state holds (ownStamp less the turn's own date). */
const earlierOwn = (s: DocState, ctx: CheckContext): RevisionKey[] =>
  revisionsOf(s.doc)
    .entries.filter((r) => r.date !== ctx.stamp.date && ownStamp(ctx.stamp, r.author, r.date))
    .map((r) => r.key);

function foreignChanged(base: DocState, draft: DocState, ctx: CheckContext): CheckStatement[] {
  const decided = new Set(ctx.decisions.flatMap((d) => [d.key, ...d.with]));
  const [was, now] = [revisionsOf(base.doc), revisionsOf(draft.doc)];
  const out: CheckStatement[] = [];
  for (const r of was.entries) {
    if (ownStamp(ctx.stamp, r.author, r.date)) continue;
    const later = now.byKey.get(r.key);
    if (decided.has(r.key)) {
      if (later !== undefined) out.push({ kind: "honesty.decision_missing", rev: r.key });
      continue;
    }
    if (!stillAs(r, was, now, ctx.stamp)) out.push({ kind: "honesty.foreign_revision_changed", rev: r.key });
  }
  return out;
}

/**
 * The receipts' texts as the accepted draft holds them. The line shows a block whose mark the turn's own pending
 * deletion removes apart from the next one (projection/flatten.ts, joinsNext); Accept joins them into the next
 * block's element, which keeps its anchor (merges.ts, remap.ts), so the first's text leads the next's and its anchor
 * goes.
 */
function acceptedTexts(draft: DocState, ctx: CheckContext): Map<AnchorId, string | null> | null {
  const want = new Map(ctx.declared.map((d) => [d.anchor, d.text]));
  const stories = shownStories(draft);
  if (stories === null) return null;
  const shown = byAnchor(stories);
  const own = (r: { readonly author: string | null; readonly date: string | null }): boolean =>
    r.author === ctx.stamp.author && r.date === ctx.stamp.date;
  const text = (a: AnchorId): string => (want.has(a) ? want.get(a) : shown.get(a)?.text) ?? "";
  for (const s of bindAnchors(viewOf(draft.doc), draft.anchors).stories)
    for (const i of struckIn(s)) {
      const [anchor, next, b] = [s.anchors[i], s.anchors[i + 1], s.story.blocks[i]];
      const mark = b?.source.k === "p" ? b.source.para.mark : null;
      if (anchor === undefined || next === undefined || mark === null || !own(mark)) continue;
      want.set(next, `${text(anchor)}${text(next)}`);
      want.set(anchor, null);
    }
  return want;
}

const struckBy = keptInPlace<readonly number[]>();
/** The blocks of a story, by their places, whose paragraph's mark or whose cell a pending deletion takes. */
const struckIn = ({ story: { blocks } }: BoundStory): readonly number[] =>
  [...struckBy(blocks, [], [], (from, to) => blocks.slice(from, to).flatMap((b, i) => (deletionOf(b)?.kind === "del" ? [from + i] : [])))].flat();
const deletionOf = ({ source: s }: ViewBlock): Revision | null => (s.k === "p" ? s.para.mark : s.k === "row" ? (s.cell?.mark ?? null) : null);

function acceptDiffers(
  accepted: DocState,
  draft: DocState,
  ctx: CheckContext,
): CheckStatement[] | null {
  const stories = shownStories(accepted);
  const want = acceptedTexts(draft, ctx);
  if (stories === null || want === null) return null;
  const now = byAnchor(stories);
  const taken = takenWithMark(draft);
  const cells = cellsTaken(draft, ctx);
  // Accept takes a struck note, and Word numbers those after it anew: a mark is compared by its note.
  const [asked, held] = noteKeys(draft, accepted);
  const out: CheckStatement[] = [];
  for (const [anchor, text] of want) {
    const got = now.get(anchor)?.text;
    if (text === null ? got === undefined : got === text) continue;
    if (text !== null && got !== undefined && held(got) === asked(text)) continue;
    if (got === undefined && (taken.has(anchor) || cells.has(anchor))) continue;
    out.push({ kind: "honesty.accept_differs", anchor, receipt: text ?? "", got: got ?? "" });
  }
  return out;
}

/**
 * The anchors of the paragraphs of the comments whose mark sits in a pending deletion: Accept takes them with it, as
 * Word does (comments/threads.ts struckMarks), such as one put on struck words (comments/struck.ts).
 */
/**
 * The cells the turn's own pending deletion takes, and the blocks in them: Accept takes them whole, so none is left to
 * hold a text, a column an earlier batch of the save deleted included.
 */
function cellsTaken(draft: DocState, ctx: CheckContext): Set<AnchorId> {
  const bound = bindAnchors(viewOf(draft.doc), draft.anchors);
  const out = new Set<AnchorId>();
  for (const s of bound.stories)
    for (const from of struckIn(s)) {
      const cell = s.story.blocks[from];
      const mark = cell?.source.k === "row" ? deletionOf(cell) : null;
      if (cell === undefined || mark?.author !== ctx.stamp.author || mark.date !== ctx.stamp.date) continue;
      // What a cell holds follows it.
      for (let i = from; i < s.story.blocks.length; i++) {
        const [path, anchor] = [s.story.blocks[i]?.path ?? [], s.anchors[i]];
        if (!cell.path.every((x, k) => path[k] === x)) break;
        if (anchor !== undefined) out.add(anchor);
      }
    }
  return out;
}

function takenWithMark(draft: DocState): Set<AnchorId> {
  const bound = bindAnchors(viewOf(draft.doc), draft.anchors);
  const wdoc = bound.view.wdoc;
  const ids = struckMarks(wdoc);
  const paras = new Set(
    [...wdoc.comments.values()].flatMap((c) => (ids.has(c.id) ? c.blocks.map((p) => p.at) : [])),
  );
  const out = new Set<AnchorId>();
  for (const s of bound.stories.filter((x) => x.story.scope === "cmt"))
    s.story.blocks.forEach((b, i) => {
      const anchor = s.anchors[i];
      if (anchor === undefined || b.source.k !== "p") return;
      if (paras.has(b.source.para.at)) out.add(anchor);
    });
  return out;
}

/**
 * The w:ids of comments the draft holds and the base does not, and of the threads they reply to: a reply may move its
 * thread's range to kept words, where Word shows it (comments/visible.ts). Also those the base holds and the draft
 * does not, a deleted thread's (delete_comment), whose markers went with it; comments.ts judges each as a thread.
 */
function freshComments(base: DocState, draft: DocState): Set<string> {
  const was = commentFacts(base);
  const now = commentFacts(draft) ?? new Map<string, CommentFact>();
  const fresh = [...now.keys()].filter((id) => was?.has(id) !== true);
  const threads = new Set(fresh.map((id) => rootIn(now, id)));
  const gone = [...(was?.keys() ?? [])].filter((id) => !now.has(id));
  return new Set([...[...now.keys()].filter((id) => threads.has(rootIn(now, id))), ...gone]);
}

/**
 * "bookmark <w:id>" of each bookmark of the draft whose name a live op of the turn declared (add_bookmark): no
 * revision records one, so Reject keeps it, and it changes no text.
 */
function ownBookmarks(draft: DocState, ctx: CheckContext): string[] {
  const names = new Set(
    (ctx.constructs ?? []).flatMap((c) => (c.kind === "bookmark" ? [c.key] : [])),
  );
  const out: string[] = [];
  if (names.size === 0) return out;
  for (const { named: n } of readDocument(draft.doc).stories)
    for (const i of placesOf(n, "w:bookmarkStart"))
      if (names.has(attr(n, i, "w", "name") ?? ""))
        out.push(`bookmark ${attr(n, i, "w", "id") ?? ""}`);
  return out;
}

/**
 * "reference <r:id>" of each header or footer relationship of the draft's main part that the base lacks: a part the
 * turn made as a section's own copy of the one it showed, which no revision records (core/ops/section-own.ts).
 */
function newReferences(base: DocState, draft: DocState): string[] {
  const main = mainDocumentPart(draft.doc);
  const known = new Set(relationshipsOf(base.doc, main).map((r) => r.id));
  return relationshipsOf(draft.doc, main)
    .filter((r) => !known.has(r.id) && (relTypeIs(r.type, "header") || relTypeIs(r.type, "footer")))
    .map((r) => `reference ${r.id}`);
}

/** The stories but the comments story, which is compared as threads (comments.ts). */
const texts = (stories: readonly (readonly Shown[])[]): (readonly Shown[])[] =>
  stories.filter((s) => s[0]?.scope !== "cmt");

const result = (statements: CheckStatement[]): CheckResult => ({
  check: "honesty",
  state: statements.length === 0 ? "pass" : "fail",
  statements,
});

/** `engine`: the paragraphs the engine's keeps wrote (kept.ts). */
export function checkHonesty(
  base: DocState,
  draft: DocState,
  ctx: CheckContext,
  engine: ReadonlySet<AnchorId> = new Set(),
): CheckResult {
  const own = newRevisions(base.doc, draft.doc, ctx.stamp);
  const stamped: CheckStatement[] = own
    .filter((r) => r.author !== ctx.stamp.author || r.date !== ctx.stamp.date)
    .map((r) => ({ kind: "honesty.wrong_author", rev: r.key, author: r.author }));
  const unsafe = own.filter((e) => e.shape !== null);
  if (unsafe.length > 0)
    return result([
      ...stamped,
      ...unsafe.map((e): CheckStatement => ({
        kind: "honesty.own_revision_unsafe",
        rev: e.key,
        shape: e.shape ?? "malformed_markup",
      })),
    ]);
  const keys = own.map((e) => e.key);
  const rejected = decideRevisions(draft, [...keys, ...earlierOwn(draft, ctx)], "reject");
  const accepted = decideRevisions(draft, keys, "accept");
  const expected = withDecisions(base, ctx);
  const prior = decideRevisions(expected, earlierOwn(expected, ctx), "reject");
  if (!rejected.ok || !accepted.ok || !prior.ok)
    return { check: "honesty", state: "silent", statements: [] };
  const keyed = keyedStories(prior.state, rejected.state);
  const accept = acceptDiffers(accepted.state, draft, ctx);
  const comments = commentStatements(base, draft, ctx, expected);
  if (keyed === null || accept === null || comments === null)
    return { check: "honesty", state: "silent", statements: [] };
  const [want, back] = keyed;
  const text =
    ctx.mode === "tracked"
      ? firstDifferences(texts(want), texts(back))
      : { statements: [], stories: new Set<string>() };
  const structure =
    ctx.mode === "tracked"
      ? structureDifferences(
          prior.state,
          rejected.state,
          text.stories,
          new Set([
            ...freshComments(base, draft),
            ...rangesPastStruck(readDocument(draft.doc)),
            ...ownBookmarks(draft, ctx),
            ...newReferences(base, draft),
          ]),
          engine,
        )
      : [];
  return result([
    ...stamped,
    ...text.statements,
    ...structure,
    ...accept,
    ...foreignChanged(base, draft, ctx),
    ...comments,
    ...constructStatements(base, expected, draft, ctx),
  ]);
}
