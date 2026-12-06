// doc.revert and a person's newer version for a deck: the proposal's live ops applied again, call by call in op
// order, each with its own op ids so it mints the anchors it minted before. A revert replays from the base without
// the reverted ops: a kept op that no longer applies (it names a unit a reverted op made) blocks it. A rebase replays
// onto the person's version: an op on a unit the person changed, or one that no longer applies, is displaced with
// both texts, and the person's version wins.
import type {
  ApplyContext,
  DeckProposalEntry,
  DisplacedOp,
  PersonChangeNote,
  RefusalReason,
} from "@agentic-office/contracts";
import type {
  AnchorId,
  AnyTarget,
  CallId,
  DraftRev,
  OpId,
  ToolActor,
} from "@agentic-office/types";
import { bindDeckAnchors } from "../../core/anchors/deck-bind.ts";
import { unitLine, unitsOf } from "../../core/deck-write/lines.ts";
import type { DeckState } from "../../core/pieces/index.ts";
import { unitWords } from "./anchors.ts";
import { composeBatch, type ApplyDeps } from "./apply.ts";
import { namedBy } from "./resolve.ts";
import type { DeckDraft } from "./types.ts";

export interface ReplayContext {
  readonly ctx: ApplyContext;
  readonly deps: ApplyDeps;
  readonly classes: boolean;
}

/** The live entries in calls, in op order. */
function groupsOf(entries: readonly DeckProposalEntry[]): DeckProposalEntry[][] {
  const out = new Map<CallId, DeckProposalEntry[]>();
  for (const e of [...entries].sort((a, b) => a.op - b.op))
    if (e.state === "live") out.set(e.call, [...(out.get(e.call) ?? []), e]);
  return [...out.values()];
}

async function runGroup(
  state: DeckDraft,
  group: readonly DeckProposalEntry[],
  r: ReplayContext,
): Promise<{ ok: true; state: DeckDraft } | { ok: false; reason: RefusalReason }> {
  const ops = group.map((e, index) => ({ op: e.source.deck, id: e.op, index }));
  const out = await composeBatch(
    state,
    ops,
    {
      base: (r.ctx.draft - 1) as DraftRev,
      draft: r.ctx.draft,
      proposal: r.ctx.proposal,
      firstOp: group[0]?.op ?? r.ctx.firstOp,
      classes: r.classes,
      usedParts: state.used,
      fonts: r.deps.fonts,
    },
    r.deps,
  );
  if (!out.ok) return out;
  const used = new Set([...state.used, ...out.value.runs.flatMap((x) => x.newParts)]);
  return { ok: true, state: { ...out.value.next, facts: null, used, turn: state.turn } };
}

export async function replayDeck(
  base: DeckDraft,
  entries: readonly DeckProposalEntry[],
  reverting: readonly OpId[],
  r: ReplayContext,
): Promise<
  | { readonly ok: true; readonly state: DeckDraft; readonly entries: readonly DeckProposalEntry[] }
  | { readonly ok: false; readonly failed: readonly OpId[] }
> {
  const marked = entries.map((e) =>
    reverting.includes(e.op) ? { ...e, state: "reverted" as const } : e,
  );
  let state: DeckDraft = { ...base, used: base.used };
  for (const g of groupsOf(marked)) {
    const out = await runGroup(state, g, r);
    if (!out.ok) return { ok: false, failed: g.map((e) => e.op) };
    state = out.state;
  }
  return { ok: true, state, entries: marked };
}

/** The units the person's version changed against the base: their anchors with what they hold now. */
export function personChanges(base: DeckState, theirs: DeckState): PersonChangeNote["blocks"] {
  const a = bindDeckAnchors(base.deck, base.anchors);
  const b = bindDeckAnchors(theirs.deck, theirs.anchors);
  const all = [
    ...new Set([...base.anchors.entries, ...theirs.anchors.entries].map((e) => e.anchor)),
  ];
  const was = unitsOf(a, all);
  const now = unitsOf(b, all);
  const out: PersonChangeNote["blocks"][number][] = [];
  for (const anchor of all) {
    const u = was.get(anchor) ?? null;
    const v = now.get(anchor) ?? null;
    if (u === null && v === null) continue;
    if (u === null) out.push({ anchor, change: "inserted", now: unitWords(theirs, anchor) });
    else if (v === null) out.push({ anchor, change: "deleted", now: null });
    else if (unitLine(base, u, true) !== unitLine(theirs, v, true))
      out.push({ anchor, change: "text", now: unitWords(theirs, anchor) });
  }
  return out;
}

export async function rebaseDeck(
  view: {
    readonly base: DeckDraft;
    readonly state: DeckDraft;
    readonly entries: readonly DeckProposalEntry[];
  },
  theirs: DeckDraft,
  by: ToolActor,
  r: ReplayContext,
): Promise<{
  readonly state: DeckDraft;
  readonly entries: readonly DeckProposalEntry[];
  readonly displaced: readonly DisplacedOp[];
  readonly blocks: PersonChangeNote["blocks"];
}> {
  const blocks = personChanges(view.base, theirs);
  const touched = new Set<AnyTarget>(blocks.map((b) => b.anchor));
  const displaced: DisplacedOp[] = [];
  const entries = [...view.entries];
  let state = theirs;
  for (const g of groupsOf(view.entries)) {
    const named = g.flatMap((e) =>
      namedBy(e.source.deck).map((n) => ({ op: e.op, anchor: n.anchor })),
    );
    const hit = named.find((n) => touched.has(n.anchor));
    const out = hit === undefined ? await runGroup(state, g, r) : null;
    if (out !== null && out.ok) {
      state = out.state;
      continue;
    }
    for (const e of g) {
      const anchor = hit?.anchor ?? named.find((n) => n.op === e.op)?.anchor ?? ("" as AnchorId);
      displaced.push({
        op: e.op,
        anchor,
        yours: unitWords(view.state, anchor),
        theirs: unitWords(theirs, anchor),
        actor: by,
      });
      const at = entries.findIndex((x) => x.op === e.op);
      if (at >= 0) entries[at] = { ...e, state: "displaced" };
    }
  }
  return { state, entries, displaced, blocks };
}
