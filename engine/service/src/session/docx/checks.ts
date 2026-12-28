// The hard checks, the card and the claim facts of one Word draft, as doc.check, doc.finish, the turn checker and
// closeTurn take them: always against the base the proposal is applied to, with what the receipts declared.
import type {
  CheckContext,
  CheckReport,
  CheckResult,
  ClaimMismatch,
  DocPolicy,
  DocSessionDeps,
  ReviewDecision,
  TurnLedger,
  TurnStatement,
  ViewContext,
} from "@agentic-office/contracts";
import { matchText } from "@agentic-office/contracts/marks";
import type { Steps } from "@agentic-office/contracts/turns";
import { keptWith } from "../../core/kept.ts";
import { buildChangeCard } from "../../core/card/index.ts";
import { boundOf, commentFacts, declaredComments, listedSets } from "../../core/comments/index.ts";
import { pendingChanges } from "../../core/revisions/registry/index.ts";
import {
  byAnchor,
  checkClaim,
  checkDraft,
  checksAhead,
  differences,
  engineKept,
  formattedBlocks,
  kindOnly,
  NOT_CHECKED,
  relabelled,
  shownStories,
  tablesRound,
  type ClaimDoc,
} from "../../core/checks/index.ts";
import { netCommentUnits } from "./comments.ts";
import { declaredConstructs, partsDiffer } from "./constructs.ts";
import { netFormatUnits } from "./format.ts";
import { linePhrase, markedBlocks, quoteIn } from "./lines.ts";
import { changedUnits } from "./receipt.ts";
import type { AnchorId, RevisionKey } from "@agentic-office/types";
import type { WordClaim, WordView } from "./types.ts";

/** The decisions of the proposal's live review ops, in the order they were made. */
export function decisionsOf(doc: WordView): ReviewDecision[] {
  return doc.entries.flatMap((e) => (e.state === "live" ? (e.decisions ?? []) : []));
}

/** The revisions decisions took: each one decided, and those that went with it. */
export const decidedKeys = (decisions: readonly ReviewDecision[]): ReadonlySet<RevisionKey> =>
  new Set(decisions.flatMap((d) => [d.key, ...d.with]));

/** What a check needs of the session: the limits a package is read under, and the policy its writes went by. */
type CheckDeps = Pick<DocSessionDeps, "limits" | "policy">;

function checkContext(doc: WordView, { limits, policy }: CheckDeps): CheckContext {
  return {
    mode: doc.mode,
    stamp: doc.stamp,
    commentsBy: policy.commentsBy ?? doc.stamp.author,
    limits,
    declared: [...doc.state.declared].map(([anchor, text]) => ({ anchor, text })),
    parts: [...doc.state.parts],
    decisions: decisionsOf(doc),
    comments: declaredComments(doc.entries),
    constructs: declaredConstructs(doc.entries, doc.state.created, doc.state.doc),
  };
}

export function viewContext(doc: WordView, policy: DocPolicy): ViewContext {
  return {
    file: doc.file,
    name: doc.name,
    draft: doc.draft,
    mode: doc.mode,
    viewer: doc.actor,
    policy,
    changedSinceBase: [...doc.changedSinceBase],
  };
}

/**
 * The blocks that differ from the base, with their accepted text now: in their text or a change a decision took, in
 * the comments they list, or in their formatting alone. A comment's own paragraph is not a block the agent changed;
 * the block it is on is.
 */
export function netChanges(doc: WordView): ClaimDoc["changed"] {
  return netParts(doc).changed;
}

/**
 * netChanges, and the blocks among them a claim may name but need not: one whose only change is its comments, which
 * the comment names, or its computed number, which another change moved.
 */
const netParts = (doc: WordView): Net => netOf(doc.state, standing(doc), () => netAnew(doc));
interface Net {
  readonly changed: ClaimDoc["changed"];
  readonly optional: ReadonlySet<AnchorId>;
}
const netOf = keptWith<Net>();

function netAnew(doc: WordView): Net {
  const now = byAnchor(shownStories(doc.state.doc) ?? []);
  const base = byAnchor(shownStories(doc.base.doc) ?? []);
  const text = differences(base, now, decidedKeys(decisionsOf(doc)))
    .filter((d) => (d.after ?? d.before)?.scope !== "cmt")
    .map((d) => ({ anchor: d.anchor, now: d.after?.text ?? null }));
  const b = boundOf(doc.base.doc);
  const d = boundOf(doc.state.doc);
  const was = b === null ? new Map() : listedSets(b);
  const is = d === null ? new Map() : listedSets(d);
  const named = new Set(text.map((x) => x.anchor));
  const [said, says] = [commentFacts(doc.base.doc), commentFacts(doc.state.doc)];
  const reworded = new Set([...(says ?? [])].flatMap(([id, c]) => (said?.has(id) === true && said.get(id)?.text !== c.text ? [c.on] : [])));
  // A block that no longer lists a comment changed too: its thread was deleted (delete_comment).
  const commented = [...new Set([...was.keys(), ...is.keys()])]
    .filter((a) => (was.get(a) !== is.get(a) || reworded.has(a)) && !named.has(a))
    .map((anchor) => ({ anchor, now: now.get(anchor)?.text ?? "" }));
  for (const c of commented) named.add(c.anchor);
  const formatted = [
    ...new Set([
      ...(formattedBlocks(doc.base.doc, doc.state.doc, engineKept(doc.entries)) ?? []),
      ...lookAnchors(doc),
    ]),
  ]
    .filter((a) => !named.has(a))
    .map((anchor) => ({ anchor, now: now.get(anchor)?.text ?? "" }));
  for (const f of formatted) named.add(f.anchor);
  const renumbered = [...relabelled(doc.base.doc, doc.state.doc).keys()]
    .filter((a) => !named.has(a))
    .map((anchor) => ({ anchor, now: now.get(anchor)?.text ?? "" }));
  return {
    changed: [...text, ...commented, ...formatted, ...renumbered],
    optional: new Set([...commented, ...renumbered].map((c) => c.anchor)),
  };
}

/**
 * The blocks this turn's live style spacing and table formats name: a style's definition or a table's own
 * properties change no paragraph, so the blocks' diff misses them, while the package's parts show them.
 */
function lookAnchors(doc: WordView): AnchorId[] {
  if (!partsDiffer(doc.base.doc, doc.state.doc)) return [];
  return doc.entries.flatMap((e) => {
    const op = e.source;
    const look =
      (op.op === "set_paragraph" && op.toStyle === true) ||
      op.op === "set_table" ||
      op.op === "set_section";
    return e.state === "live" && look ? [op.anchor] : [];
  });
}

/**
 * Something to save: shown text that differs from the base, a decision, which can leave the shown text alone, or a
 * declared construct write that does (a link, a control's tag, a custom XML entry), or a table of contents updated or a
 * field filled inside a content control, which shows as one block, or an item of a section in one, or a style made,
 * whose part differs.
 */
export function hasChanges(doc: WordView): boolean {
  const unshown =
    declaredConstructs(doc.entries, doc.state.created, doc.state.doc).length > 0 ||
    doc.entries.some((e) => e.state === "live" && ["update_toc", "set_field", "repeat_item", "make_style"].includes(e.source.op));
  return (
    netChanges(doc).length > 0 ||
    decisionsOf(doc).length > 0 ||
    (unshown && partsDiffer(doc.base.doc, doc.state.doc))
  );
}

/**
 * netChanges with each text now as a phrase of its line, at most 60 characters and whole words, so the claim the
 * turn check offers keeps the marks it shows and cuts none.
 */
export function markedChanges(doc: WordView): ClaimDoc["changed"] {
  const blocks = markedBlocks(doc.state.doc);
  return netChanges(doc).map((c) =>
    c.now === null ? c : { ...c, now: linePhrase(blocks, c.anchor, c.now) },
  );
}

/** A claim's quotes in the notation, as the match text they name: what the claims check compares. */
export function claimInMatchText(j: WordClaim): WordClaim {
  const c = j.claim;
  const claim =
    c.outcome === "edited"
      ? { ...c, changes: c.changes.map((x) => ({ ...x, now: matchText(x.now) })) }
      : c.outcome === "asked"
        ? {
            ...c,
            question: {
              ...c.question,
              evidence: c.question.evidence.map((e) => ({ ...e, quote: matchText(e.quote) })),
            },
          }
        : c;
  return { ...j, claim, byText: j.byText.map((x) => ({ ...x, now: matchText(x.now) })) };
}

/** The tables of the base or the draft that hold a changed block, or that changed: a claim may name one for all. */
function changedTables(
  view: WordView,
  changed: ClaimDoc["changed"],
): NonNullable<ClaimDoc["tables"]> {
  const hit = new Set(changed.map((c) => c.anchor));
  const near = [view.base.doc, view.state.doc].flatMap((state) => [...tablesRound(state, hit).keys()]);
  // One that holds such a block in the one draft is told as the other has it too.
  const [was, now] = [tablesRound(view.base.doc, near), tablesRound(view.state.doc, near)];
  const out = new Map<AnchorId, { members: AnchorId[]; text: string | null }>();
  for (const anchor of new Set([...was.keys(), ...now.keys()])) {
    const [had, has] = [was.get(anchor)?.members ?? [], now.get(anchor)?.members ?? []];
    if (hit.has(anchor) || [had, has].some((x) => x.some((m) => hit.has(m))))
      out.set(anchor, { members: [...new Set([...had, ...has])], text: now.get(anchor)?.text ?? null });
  }
  return out;
}

/** v1's claims check. Word's anchors do not move, so a claimed anchor names its block in every draft. */
export function judgeClaim(j: WordClaim): ClaimMismatch[] {
  const docs = j.drafts.map(({ view, ledger }): ClaimDoc => {
    const { changed, optional } = netParts(view);
    const shown = byAnchor(shownStories(view.state.doc) ?? []);
    return {
      name: view.name,
      file: view.file,
      changed,
      texts: { get: (anchor) => shown.get(anchor)?.text },
      ledger,
      tables: changedTables(view, changed),
      unclaimed: new Set(optional),
    };
  });
  return checkClaim({
    claim: j.claim,
    docs,
    searchedAbsent: j.searchedAbsent,
    byText: j.byText,
  });
}

const checksOf = keptWith<readonly CheckResult[]>();

/** The checks of a draft as it stands, which a close asks for again after the claim did. */
export const hardChecks = (doc: WordView, deps: CheckDeps): readonly CheckResult[] =>
  checksOf(doc.state, standing(doc), () => checkDraft(doc.base.doc, doc.state.doc, doc.entries, checkContext(doc, deps)));

/** What the hard checks of a draft look at, in steps. */
export const hardChecksAhead = (doc: WordView, deps: CheckDeps): Steps<void> => checksAhead(doc.base.doc, doc.state.doc, checkContext(doc, deps));

/** What a draft's checks and its net changes are read from besides its state: its base, and the entries it has so far. */
const standing = (doc: WordView): readonly unknown[] => [doc.base, doc.mode, doc.stamp, doc.entries, doc.entries.length, doc.entries.at(-1)];

/** `marks`: the figures as the lines print them, each where its block holds it. */
function card(doc: WordView, ledger: TurnLedger, marks: boolean): CheckReport["card"] {
  const decisions = decisionsOf(doc);
  const built = buildChangeCard(
    doc.base.doc,
    doc.state.doc,
    doc.name,
    ledger,
    decisions.length,
    doc.mode,
    engineKept(doc.entries),
  );
  const c =
    decisions.length === 0
      ? built
      : {
          ...built,
          review: decisions.map((d) => ({ choice: d.choice, author: d.author, kind: d.kind })),
        };
  const pending = pendingChanges(doc.state.doc.doc, doc.actor.author);
  if (pending > c.tracked) return figuresMarked({ ...c, pending }, doc, marks);
  return figuresMarked(c, doc, marks);
}

/** The card's figures as the lines print them, when they print marks. */
function figuresMarked(c: CheckReport["card"], doc: WordView, marks: boolean): CheckReport["card"] {
  if (!marks || c.figures.length === 0) return c;
  const was = markedBlocks(doc.base.doc);
  const now = markedBlocks(doc.state.doc);
  const figures = c.figures.map((f) => ({
    ...f,
    before: quoteIn(was, f.anchor, f.before),
    after: quoteIn(now, f.anchor, f.after),
  }));
  return { ...c, figures };
}

export function checkReport(
  doc: WordView,
  deps: CheckDeps,
  ledger: TurnLedger,
  claims: CheckResult,
  marks = false,
): CheckReport {
  const results = [...hardChecks(doc, deps), claims];
  return {
    doc: doc.name,
    draft: doc.draft,
    verdict: results.some((r) => r.state === "fail") ? "fail" : "pass",
    ran: results.map((r) => r.check),
    notChecked: NOT_CHECKED,
    results,
    card: card(doc, ledger, marks),
  };
}

/** The draft's net changes against its base and its card, as the turn statement lists them. */
export function statementOf(
  doc: WordView,
  ledger: TurnLedger,
  marks = false,
): Pick<TurnStatement["documents"][number], "changes" | "card"> {
  const diffs = differences(
    byAnchor(shownStories(doc.base.doc) ?? []),
    byAnchor(shownStories(doc.state.doc) ?? []),
    decidedKeys(decisionsOf(doc)),
  );
  return {
    changes: [
      ...changedUnits(
        diffs.filter((d) => (d.after ?? d.before)?.scope !== "cmt" && !kindOnly(d)),
        doc.actor,
      ),
      ...netCommentUnits(doc.base.doc, doc.state.doc, doc.actor),
      ...netFormatUnits(doc.base.doc, doc.state.doc, doc.actor, engineKept(doc.entries)),
    ],
    card: card(doc, ledger, marks),
  };
}
