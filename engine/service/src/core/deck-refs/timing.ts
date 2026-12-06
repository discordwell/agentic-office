// The timing holders. timing_targets: a deleted piece takes every effect whose targets are all its own, then every
// p:video and p:audio node that plays it, then every interactive sequence it triggers, then every time node left
// empty, then p:timing when nothing is left, each listed by its preset class or kind; an effect that also targets a
// piece that stays refuses with animation_shared. timing_ranges: p:txEl/p:pRg indexes follow the paragraph map; a
// range wholly deleted or wholly moved to another box goes with its effect and is listed, a range that loses part of
// its paragraphs refuses, and a new bullet in a body built one paragraph at a time is said to show from the start. A
// text edit inside a paragraph never reaches here.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { attr, descendants, int, isEl, kid, P } from "../pml/xml.ts";
import { childElements, isElement } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import {
  inSlide,
  NOTHING,
  type BodyChange,
  type DeckReferenceHolder,
  type HolderContext,
  type HolderResult,
  type SlideChange,
  type TokenEdit,
} from "./holders.ts";

const PRESET: Readonly<Record<string, string>> = {
  entr: "entrance effect",
  exit: "exit effect",
  emph: "emphasis effect",
  path: "motion path",
  verb: "action effect",
  mediacall: "media effect",
};

/** The p:par of an effect: the time node with a preset class. */
function effectPars(t: XmlTokens, timing: number): number[] {
  return descendants(t, timing, "par", P).filter((par) => {
    const cTn = kid(t, par, "cTn", P);
    return cTn !== undefined && attr(t, cTn, "presetClass") !== undefined;
  });
}

const spidOf = (t: XmlTokens, spTgt: number): number | null => int(attr(t, spTgt, "spid"));

/** The shape targets an effect's behaviours name, its own start conditions left out. */
function behaviourTargets(t: XmlTokens, par: number): number[] {
  const cTn = kid(t, par, "cTn", P);
  const conds = cTn === undefined ? undefined : kid(t, cTn, "stCondLst", P);
  const skip = conds === undefined ? null : { from: conds, to: t.pair[conds] ?? conds };
  return descendants(t, par, "spTgt", P).filter(
    (s) => skip === null || s < skip.from || s > skip.to,
  );
}

function within(t: XmlTokens, el: number, outer: ReadonlySet<number>): boolean {
  for (let p: number = el; p !== -1; p = t.parent[p] ?? -1) if (outer.has(p)) return true;
  return false;
}

/** The kind a removed node is listed by: "entrance effect", "media node", "interactive sequence". */
function kindOf(t: XmlTokens, el: number): string {
  if (isEl(t, el, "video", P)) return "video node";
  if (isEl(t, el, "audio", P)) return "audio node";
  if (isEl(t, el, "seq", P)) return "interactive sequence";
  const cTn = kid(t, el, "cTn", P);
  return PRESET[attr(t, cTn ?? el, "presetClass") ?? ""] ?? "animation effect";
}

/** Time containers whose children are all removed, and p:timing when nothing in it is left. */
export function emptiedNodes(t: XmlTokens, timing: number, removed: Set<number>): void {
  const lists = ["childTnLst", "tnLst", "bldLst"].flatMap((n) => descendants(t, timing, n, P));
  for (let changed = true; changed;) {
    changed = false;
    for (const list of lists) {
      if (within(t, list, removed)) continue;
      const kids = childElements(t, list);
      if (kids.length === 0 || !kids.every((k) => removed.has(k))) continue;
      const parent = t.parent[list] ?? -1;
      const owner = isEl(t, list, "childTnLst", P) ? (t.parent[parent] ?? -1) : list;
      if (owner >= 0 && !removed.has(owner)) {
        removed.add(owner);
        changed = true;
      }
    }
  }
  const left = childElements(t, timing).some(
    (k) => !removed.has(k) && childElements(t, k).some((c) => !removed.has(c)),
  );
  if (!left) removed.add(timing);
}

const lines = (t: XmlTokens, els: readonly number[], of: string): string[] => {
  const counts = new Map<string, number>();
  for (const el of els) counts.set(kindOf(t, el), (counts.get(kindOf(t, el)) ?? 0) + 1);
  return [...counts].map(([k, n]) => `${n} ${k}${n === 1 ? "" : "s"} of {${of}}`);
};

function shared(anchor: AnchorId, targets: readonly AnchorId[]): HolderResult {
  const reason: RefusalReason = { code: "animation_shared", anchor, targets };
  return { ok: false, reason };
}

/** animation_shared on `anchor` with the other pieces its effect `par` shows: none when there is no effect. */
function sharedBy(
  ctx: HolderContext,
  t: XmlTokens,
  par: number | null,
  anchor: AnchorId,
): HolderResult {
  const ids = par === null ? [] : behaviourTargets(t, par).flatMap((s) => spidOf(t, s) ?? []);
  const others = [...new Set(ids)].flatMap((id) => ctx.anchorOfId(id) ?? []);
  return shared(
    anchor,
    others.filter((a) => a !== anchor),
  );
}

function timingOf(change: SlideChange): number | null {
  const tm = change.slide.timing;
  return tm === null ? null : tm.src.token;
}

/** timing_targets: effects, media nodes and interactive sequences of deleted pieces. */
/** Effects whose every target a delete takes go; one that also shows a piece that stays refuses. */
function effectsGone(
  ctx: HolderContext,
  t: XmlTokens,
  timing: number,
  owner: ReadonlyMap<number, AnchorId>,
): number[] | HolderResult {
  const gone: number[] = [];
  for (const par of effectPars(t, timing)) {
    const ids = behaviourTargets(t, par).flatMap((s) => spidOf(t, s) ?? []);
    const hit = ids.find((id) => owner.has(id));
    if (hit === undefined) continue;
    const stay = [...new Set(ids.filter((id) => !owner.has(id)))];
    const anchor = owner.get(hit);
    if (stay.length > 0 && anchor !== undefined)
      return shared(
        anchor,
        stay.flatMap((id) => ctx.anchorOfId(id) ?? []),
      );
    gone.push(par);
  }
  return gone;
}

/** The first shape a node's child list names: a media node's piece, or what triggers an interactive sequence. */
function firstTarget(t: XmlTokens, el: number | undefined): number | null {
  const s = el === undefined ? undefined : descendants(t, el, "spTgt", P)[0];
  return s === undefined ? null : spidOf(t, s);
}

/** p:video and p:audio nodes that play a deleted piece, and interactive sequences one triggers. */
function nodesGone(t: XmlTokens, timing: number, owner: ReadonlyMap<number, AnchorId>): number[] {
  const media = ["video", "audio"]
    .flatMap((n) => descendants(t, timing, n, P))
    .filter((m) => owner.has(firstTarget(t, kid(t, m, "cMediaNode", P)) ?? -1));
  const seqs = descendants(t, timing, "seq", P).filter((seq) => {
    const cTn = kid(t, seq, "cTn", P);
    if (cTn === undefined || attr(t, cTn, "nodeType") !== "interactiveSeq") return false;
    return owner.has(firstTarget(t, kid(t, cTn, "stCondLst", P)) ?? -1);
  });
  return [...media, ...seqs];
}

/** timing_targets: effects, media nodes and interactive sequences of deleted pieces. */
function deletedTargets(ctx: HolderContext, change: SlideChange): HolderResult {
  const timing = timingOf(change);
  if (timing === null || change.deleted.length === 0) return NOTHING;
  const t = change.t;
  const owner = new Map<number, AnchorId>();
  for (const d of change.deleted) for (const id of d.ids) owner.set(id, d.anchor);
  const effects = effectsGone(ctx, t, timing, owner);
  if (!Array.isArray(effects)) return effects;
  const gone = [...effects, ...nodesGone(t, timing, owner)];
  for (const g of gone) ctx.removed.add(g);
  const left = descendants(t, timing, "spTgt", P).find(
    (s) => owner.has(spidOf(t, s) ?? -1) && !within(t, s, ctx.removed),
  );
  const named = left === undefined ? undefined : owner.get(spidOf(t, left) ?? -1);
  if (left !== undefined && named !== undefined) return sharedBy(ctx, t, effectOf(t, left), named);
  const reaches = (g: number, ids: readonly number[]): boolean =>
    behaviourTargets(t, g)
      .concat(descendants(t, g, "spTgt", P))
      .some((s) => ids.includes(spidOf(t, s) ?? -1));
  const removed = change.deleted.flatMap((d) =>
    lines(
      t,
      gone.filter((g) => reaches(g, d.ids)),
      d.anchor,
    ),
  );
  emptiedNodes(t, timing, ctx.removed);
  return { ok: true, edits: gone.map((g) => ({ remove: g })), removed, said: [] };
}

interface Range {
  readonly spTgt: number;
  readonly pRg: number;
  readonly body: BodyChange;
  readonly st: number;
  readonly end: number;
}

function rangesOf(t: XmlTokens, timing: number, bodies: readonly BodyChange[]): Range[] {
  return descendants(t, timing, "spTgt", P).flatMap((s) => {
    const body = bodies.find((b) => b.spid === spidOf(t, s));
    const txEl = kid(t, s, "txEl", P);
    const pRg = txEl === undefined ? undefined : kid(t, txEl, "pRg", P);
    const st = pRg === undefined ? null : int(attr(t, pRg, "st"));
    const end = pRg === undefined ? null : int(attr(t, pRg, "end"));
    return body === undefined || pRg === undefined || st === null || end === null
      ? []
      : [{ spTgt: s, pRg, body, st, end }];
  });
}

/** What a range becomes: renumbered, gone with its effect, or refused. */
function mapRange(
  r: Range,
): { readonly st: number; readonly end: number } | "deleted" | "moved" | "split" {
  const fates = Array.from({ length: r.end - r.st + 1 }, (_, k) => r.body.fates[r.st + k]);
  if (fates.every((f) => f === "deleted")) return "deleted";
  if (fates.every((f) => f === "moved")) return "moved";
  if (!fates.every((f) => typeof f === "number")) return "split";
  const n = fates;
  return n.every((x, k) => k === 0 || x === (n[k - 1] ?? 0) + 1)
    ? { st: n[0] ?? 0, end: n.at(-1) ?? 0 }
    : "split";
}

/** The effect a range's target belongs to: its p:par with a preset class. */
function effectOf(t: XmlTokens, el: number): number | null {
  for (let p = t.parent[el] ?? -1; p !== -1; p = t.parent[p] ?? -1) {
    if (!isEl(t, p, "par", P)) continue;
    const cTn = kid(t, p, "cTn", P);
    if (cTn !== undefined && attr(t, cTn, "presetClass") !== undefined) return p;
  }
  return null;
}

/** timing_ranges: paragraph ranges after paragraphs inserted, deleted or moved. */
function paragraphRanges(ctx: HolderContext, change: SlideChange): HolderResult {
  const timing = timingOf(change);
  if (timing === null || change.bodies.length === 0) return NOTHING;
  const t = change.t;
  const edits: TokenEdit[] = [];
  const removed: string[] = [];
  for (const r of rangesOf(t, timing, change.bodies)) {
    if (within(t, r.spTgt, ctx.removed)) continue;
    const m = mapRange(r);
    if (typeof m === "object") {
      if (m.st !== r.st) edits.push({ token: r.pRg, attr: "st", value: String(m.st) });
      if (m.end !== r.end) edits.push({ token: r.pRg, attr: "end", value: String(m.end) });
      continue;
    }
    const par = effectOf(t, r.spTgt);
    if (m === "split" || par === null) return sharedBy(ctx, t, par, r.body.anchor);
    const others = behaviourTargets(t, par).filter(
      (s) => !rangesOf(t, par, [r.body]).some((x) => x.spTgt === s && mapRange(x) === m),
    );
    if (others.length > 0) return sharedBy(ctx, t, par, r.body.anchor);
    if (!ctx.removed.has(par)) {
      ctx.removed.add(par);
      edits.push({ remove: par });
      removed.push(
        `1 ${kindOf(t, par)} of {${r.body.anchor}}${m === "moved" ? ", whose bullet moved to another box" : ""}`,
      );
    }
  }
  emptiedNodes(t, timing, ctx.removed);
  const built = new Set(
    (change.slide.timing?.builds ?? []).filter((b) => b.build === "p").map((b) => b.spid),
  );
  const said = change.bodies
    .filter((b) => b.added.length > 0 && built.has(b.spid))
    .map(
      (b) =>
        `{${b.anchor}} is built one bullet at a time: ${b.added.length === 1 ? "its new bullet shows" : "its new bullets show"} from the start`,
    );
  return { ok: true, edits, removed, said };
}

/** Every spid the slide's timing still names after the removals, for the effect guard. */
export function namedSpids(t: XmlTokens, timing: number): number[] {
  const out: number[] = [];
  for (let i = timing; i <= (t.pair[timing] ?? timing); i++) {
    if (!isElement(t, i)) continue;
    const spid = attr(t, i, "spid");
    if (spid !== undefined && int(spid) !== null) out.push(int(spid) ?? 0);
  }
  return out;
}

export const TIMING_TARGETS: DeckReferenceHolder = inSlide(
  "timing_targets",
  ["piece_deleted"],
  deletedTargets,
);
export const TIMING_RANGES: DeckReferenceHolder = inSlide(
  "timing_ranges",
  ["paragraphs"],
  paragraphRanges,
);
