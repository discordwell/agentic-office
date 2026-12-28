// The timing holders. timing_targets: a deleted piece takes every effect whose targets are all its own, then every
// p:video and p:audio node that plays it, then every interactive sequence it triggers, then, of an effect that also
// shows a piece that stays, what shows the deleted one, then every time node left empty, then p:timing when nothing is
// left, each listed by its preset class or kind. timing_ranges: p:txEl/p:pRg indexes follow the paragraph map: a range
// goes on from the paragraph that heads it over those of its own that stay beside it and what was put in among them,
// and one none of whose paragraphs stays goes as a deleted piece's target does. One of its own moved out of it is
// listed. A new bullet no range takes, in a body built one paragraph at a time, is said to show from the start. A text
// edit inside a paragraph never reaches here.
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

/** The p:par of each effect: the time node with a preset class, or, as some programs write one, of behaviours without. */
function effectPars(t: XmlTokens, timing: number): number[] {
  const all = descendants(t, timing, "par", P);
  const preset = new Set(all.filter((par) => attr(t, kid(t, par, "cTn", P) ?? par, "presetClass") !== undefined));
  const plain = all.filter((par) => {
    const cTn = kid(t, par, "cTn", P);
    const list = cTn === undefined ? undefined : kid(t, cTn, "childTnLst", P);
    return list !== undefined && childElements(t, list).some((k) => !["par", "seq", "excl"].some((n) => isEl(t, k, n, P)));
  });
  return [...preset, ...plain.filter((par) => !within(t, par, preset))];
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

function timingOf(change: SlideChange): number | null {
  const tm = change.slide.timing;
  return tm === null ? null : tm.src.token;
}

/** The effects all of whose targets are among `gone`, marked removed. */
function effectsGone(ctx: HolderContext, t: XmlTokens, timing: number, gone: ReadonlySet<number>): number[] {
  const out = effectPars(t, timing).filter((par) => {
    const targets = behaviourTargets(t, par);
    return targets.length > 0 && !within(t, par, ctx.removed) && targets.every((s) => gone.has(s));
  });
  for (const par of out) ctx.removed.add(par);
  return out;
}

/** The time nodes that still name one of `gone`, each a part of an effect that stays, marked removed. */
function partsGone(ctx: HolderContext, t: XmlTokens, gone: ReadonlySet<number>): number[] {
  const out: number[] = [];
  for (const s of gone) {
    let node = s;
    while (node !== -1 && !isEl(t, t.parent[node] ?? -1, "childTnLst", P)) node = t.parent[node] ?? -1;
    if (node === -1 || within(t, s, ctx.removed)) continue;
    ctx.removed.add(node);
    out.push(node);
  }
  return out;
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
  const named = new Set(descendants(t, timing, "spTgt", P).filter((s) => owner.has(spidOf(t, s) ?? -1)));
  const effects = effectsGone(ctx, t, timing, named);
  const nodes = nodesGone(t, timing, owner);
  for (const n of nodes) ctx.removed.add(n);
  const gone = [...effects, ...nodes, ...partsGone(ctx, t, named)];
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

/** What of a slide's p:timing goes with shapes that leave it, by their ids: each effect of theirs alone, and what is then left empty. */
export function goneWith(t: XmlTokens, timing: number, ids: ReadonlySet<number>): ReadonlySet<number> {
  const removed = new Set<number>();
  const ctx = { removed } as unknown as HolderContext;
  const named = new Set(descendants(t, timing, "spTgt", P).filter((s) => ids.has(spidOf(t, s) ?? -1)));
  effectsGone(ctx, t, timing, named);
  for (const n of nodesGone(t, timing, new Map([...ids].map((id) => [id, "" as AnchorId])))) removed.add(n);
  partsGone(ctx, t, named);
  for (const list of descendants(t, timing, "bldLst", P)) for (const b of childElements(t, list)) if (ids.has(spidOf(t, b) ?? -1)) removed.add(b);
  emptiedNodes(t, timing, removed);
  return removed;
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

/** Where the paragraphs of a range are now, in the order it had them; the first heads it. */
const stayOf = (r: Range): number[] =>
  r.body.fates.slice(r.st, r.end + 1).filter((f): f is number => typeof f === "number");

/**
 * The range now, or null where none of its paragraphs stays: from the one that heads it, both ways, as far as another
 * of its own stands with no paragraph that heads another range between them.
 */
function rangeNow(r: Range, all: readonly Range[]): { readonly st: number; readonly end: number } | null {
  const stay = stayOf(r);
  const [head] = stay;
  if (head === undefined) return null;
  const others = new Set(
    all.flatMap((x) => (x.body !== r.body || (x.st >= r.st && x.st <= r.end) ? [] : stayOf(x).slice(0, 1))),
  );
  const reach = (step: 1 | -1): number => {
    const far = step === 1 ? Math.max(...stay) : Math.min(...stay);
    let to = head;
    for (let n = head; n !== far && !others.has(n + step);) {
      n += step;
      if (stay.includes(n)) to = n;
    }
    return to;
  };
  return { st: reach(-1), end: reach(1) };
}

/** timing_ranges: paragraph ranges after paragraphs inserted, deleted or moved. */
function paragraphRanges(ctx: HolderContext, change: SlideChange): HolderResult {
  const timing = timingOf(change);
  if (timing === null || change.bodies.length === 0) return NOTHING;
  const t = change.t;
  const edits: TokenEdit[] = [];
  const removed: string[] = [];
  const ranges = rangesOf(t, timing, change.bodies).filter((r) => !within(t, r.spTgt, ctx.removed));
  const shown = new Map<BodyChange, { readonly st: number; readonly end: number }[]>();
  for (const r of ranges) {
    const now = rangeNow(r, ranges);
    if (now === null) continue;
    if (now.st !== r.st) edits.push({ token: r.pRg, attr: "st", value: String(now.st) });
    if (now.end !== r.end) edits.push({ token: r.pRg, attr: "end", value: String(now.end) });
    shown.set(r.body, [...(shown.get(r.body) ?? []), now]);
  }
  // A range that named no paragraph of the box before either is left as it is.
  const lost = ranges.filter((r) => r.st < r.body.fates.length && stayOf(r).length === 0);
  for (const body of change.bodies)
    for (const moved of [false, true]) {
      const gone = new Set(lost.flatMap((r) => (r.body === body && (body.fates[r.st] === "moved") === moved ? [r.spTgt] : [])));
      const els = [...effectsGone(ctx, t, timing, gone), ...partsGone(ctx, t, gone)];
      edits.push(...els.map((remove) => ({ remove })));
      removed.push(...lines(t, els, body.anchor).map((l) => (moved ? `${l}, whose bullet moved to another box` : l)));
    }
  emptiedNodes(t, timing, ctx.removed);
  const isShown = (b: BodyChange, n: number): boolean => (shown.get(b) ?? []).some((r) => n >= r.st && n <= r.end);
  for (const b of change.bodies) {
    const apart = new Set(ranges.flatMap((r) => (r.body === b ? stayOf(r).filter((n) => !isShown(b, n)) : [])));
    if (apart.size > 0)
      removed.push(`the animation of ${apart.size} ${apart.size === 1 ? "bullet" : "bullets"} of {${b.anchor}}, moved away from those shown with it`);
  }
  const built = new Set(
    (change.slide.timing?.builds ?? []).filter((b) => b.build === "p").map((b) => b.spid),
  );
  const said = change.bodies.flatMap((b) => {
    const alone = b.added.filter((n) => !isShown(b, n));
    if (alone.length === 0 || !built.has(b.spid)) return [];
    return `{${b.anchor}} is built one bullet at a time: ${alone.length === 1 ? "its new bullet shows" : "its new bullets show"} from the start`;
  });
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
