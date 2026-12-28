// Deciding revisions by key: direct mode accepts its own batch's revisions, the honesty check rejects a turn's own,
// and doc.review decides other authors'. Every kind is decided, in every story: a first pass of splices per part
// (decide.ts), then the paragraphs whose mark went, then each property rewrite in its own pass, then the words of cells
// an accepted merge joined to the one above (cell-words.ts), then the links and controls the decision emptied, the
// notes whose reference went and the comments whose reference or markers went (notes.ts), and last the halves of a
// split revision that it left side by side (rejoin.ts) and, where changes were accepted, the runs of one look they
// parted (joined-runs.ts).
import type { DocState, OpenDocument, RevisionShape } from "@agentic-office/contracts";
import type { PartName, RevisionKey } from "@agentic-office/types";
import { packagePart, replaceParts } from "../../opc/index.ts";
import { revisionsOf, type RawEntry } from "../registry/index.ts";
import { attr, nameElements, type Named } from "../../wml/index.ts";
import { spliceXml } from "../../xml/index.ts";
import { joinedRuns, seamsOf, type Seams } from "./joined-runs.ts";
import { wordsJoined } from "./cell-words.ts";
import { decidePart, type ReviewChoice, type Target } from "./decide.ts";
import { mergeParagraph, type Merge } from "./merges.ts";
import { rejoinSplices } from "./rejoin.ts";
import { remap } from "./remap.ts";
import { rewriteSplice } from "./restore.ts";
import {
  commentPass,
  commentsBefore,
  emptied,
  notePass,
  referencedNotes,
  wrapperPass,
  type Emptied,
} from "./notes.ts";
import { ordinals, Survivors } from "./survivors.ts";

function named(doc: OpenDocument, part: PartName): Named {
  const xml = packagePart(doc, part)?.xml;
  if (xml === null || xml === undefined) throw new Error(`review: ${part} is not an XML part`);
  return nameElements(xml.tokens);
}

function write(doc: OpenDocument, part: PartName, text: string): OpenDocument {
  const r = replaceParts(doc, [{ part, text }]);
  if (!r.ok) throw new Error(`review: ${part} no longer reads: ${r.refusal.detail}`);
  return r.doc;
}

export type Decided =
  | {
      readonly ok: true;
      readonly state: DocState;
      /** The entries decided, in document order. */
      readonly decided: readonly RawEntry[];
      /** By a decided entry's key: the revisions that went with it, such as a deletion inside a rejected insertion. */
      readonly taken: ReadonlyMap<RevisionKey, readonly RevisionKey[]>;
      /** By an accepted cell merge's key: the words of a cell that went into the one it is joined to. */
      readonly raised: ReadonlyMap<RevisionKey, string>;
    }
  | { readonly ok: false; readonly key: RevisionKey; readonly shape: RevisionShape };

interface Pass {
  doc: OpenDocument;
  readonly survivors: Map<PartName, Survivors>;
}

function firstPass(
  pass: Pass,
  part: PartName,
  targets: readonly Target[],
  emptiedBy: Map<PartName, Emptied>,
): readonly string[] {
  const n = named(pass.doc, part);
  const d = decidePart(n, targets);
  emptiedBy.set(part, emptied(n, d.removed));
  const s = new Survivors(n);
  s.remove(n, d.removed);
  pass.survivors.set(part, s);
  const pOrd = ordinals(n, "w:p");
  const merges = d.merges.map((p) => pOrd.get(p) ?? -1).filter((o) => o >= 0);
  pass.doc = write(pass.doc, part, spliceXml(n.t.source, d.splices));
  mergePass(
    pass,
    part,
    s,
    [...new Set(merges)].sort((a, b) => b - a),
  );
  return d.rewrites.map((r) => JSON.stringify([r.name, r.id, r.choice]));
}

/** True when no two joins share a receiving paragraph or touch each other's source: then one rewrite does them all. */
function apart(joins: readonly Merge[]): boolean {
  const into = joins.flatMap((m) => (m.into === null ? [] : [m.into]));
  if (new Set(into).size < into.length) return false;
  const splices = joins.flatMap((m) => m.splices).sort((a, b) => a.from - b.from || a.to - b.to);
  return splices.every((x, i) => i === 0 || x.from >= (splices[i - 1]?.to ?? 0));
}

/**
 * The paragraphs whose mark went (old ordinals, last first), each joined to its neighbour: in one rewrite of the part
 * when the joins are apart, so a decision's time grows with its joins and not with joins times the part's length.
 */
function mergePass(pass: Pass, part: PartName, s: Survivors, olds: readonly number[]): void {
  if (olds.length === 0) return;
  const n = named(pass.doc, part);
  const token = new Map([...ordinals(n, "w:p")].map(([t, o]) => [o, t] as const));
  const joins = olds.flatMap((old) => {
    const p = token.get(s.now("w:p", old));
    const m = p === undefined ? null : mergeParagraph(n, p);
    return m === null ? [] : [m];
  });
  if (apart(joins)) {
    s.remove(
      n,
      joins.flatMap((m) => m.removed),
    );
    pass.doc = write(
      pass.doc,
      part,
      spliceXml(
        n.t.source,
        joins.flatMap((m) => m.splices),
      ),
    );
    return;
  }
  for (const old of olds) {
    const m2 = named(pass.doc, part);
    const at = [...ordinals(m2, "w:p").entries()].find(([, o]) => o === s.now("w:p", old))?.[0];
    const m = at === undefined ? null : mergeParagraph(m2, at);
    if (m === null) continue;
    s.remove(m2, m.removed);
    pass.doc = write(pass.doc, part, spliceXml(m2.t.source, m.splices));
  }
}

function rewritePass(pass: Pass, part: PartName, rewrite: string): void {
  const [name, id, choice] = JSON.parse(rewrite) as [string, string, ReviewChoice];
  const n = named(pass.doc, part);
  const splice = rewriteSplice(n, name, id, choice);
  if (splice !== null) pass.doc = write(pass.doc, part, spliceXml(n.t.source, [splice]));
}

/**
 * A part's property rewrites: in one rewrite of the part when no two meet, so a decision of many format changes reads
 * the part once; else each in its own pass, as before.
 */
function rewritesPass(pass: Pass, part: PartName, rewrites: readonly string[]): void {
  if (rewrites.length === 0) return;
  const n = named(pass.doc, part);
  const splices = rewrites.flatMap((r) => {
    const [name, id, choice] = JSON.parse(r) as [string, string, ReviewChoice];
    const s = rewriteSplice(n, name, id, choice);
    return s === null ? [] : [s];
  });
  const sorted = [...splices].sort((a, b) => a.from - b.from || a.to - b.to);
  if (sorted.every((x, i) => i === 0 || x.from >= (sorted[i - 1]?.to ?? 0))) {
    if (sorted.length > 0) pass.doc = write(pass.doc, part, spliceXml(n.t.source, sorted));
    return;
  }
  for (const r of rewrites) rewritePass(pass, part, r);
}

/** A cell whose accepted merge joins it anew, by its order among the part's cells before the decision. */
interface JoinedCell {
  readonly key: RevisionKey;
  readonly part: PartName;
  readonly old: number;
}

/**
 * The cells an accepted merge joins that stood alone before it, those that go on with one above first: a merge that
 * only starts at another cell than it did showed no words of the cells under it before either.
 */
function joinedAnew(raw: ReturnType<typeof revisionsOf>, decided: readonly RawEntry[]): JoinedCell[] {
  const out: (JoinedCell & { readonly starts: boolean })[] = [];
  for (const e of decided) {
    const [n, el] = [raw.named.get(e.part), e.elements[0]?.el ?? -1];
    if (n === undefined || n.name[el] !== "w:cellMerge") continue;
    const [now, was] = [attr(n, el, "w", "vMerge"), attr(n, el, "w", "vMergeOrig")];
    if (now === undefined || was !== undefined) continue;
    const old = ordinals(n, "w:tc").get(n.t.parent[n.t.parent[el] ?? -1] ?? -1);
    if (old !== undefined) out.push({ key: e.key, part: e.part, old, starts: now === "rest" });
  }
  return out.sort((a, b) => Number(a.starts) - Number(b.starts));
}

/** Takes the words of the cells an accepted merge joins up into the cell they are joined to (cell-words.ts). */
function raisePass(pass: Pass, cells: readonly JoinedCell[]): Map<RevisionKey, string> {
  const out = new Map<RevisionKey, string>();
  for (const c of cells)
    for (;;) {
      const s = pass.survivors.get(c.part);
      const n = named(pass.doc, c.part);
      const at = s?.now("w:tc", c.old) ?? -1;
      const tc = [...ordinals(n, "w:tc").entries()].find(([, o]) => o === at)?.[0];
      const up = tc === undefined ? null : wordsJoined(n, tc);
      if (s === undefined || up === null) break;
      s.moveUp(n, up.from, up.at, up.gone?.from ?? up.at);
      pass.doc = write(pass.doc, c.part, spliceXml(n.t.source, up.splices));
      out.set(c.key, [out.get(c.key), up.words].filter((x) => x !== undefined && x !== "").join(" | "));
    }
  return out;
}

/** Revisions gone after the decision that it did not name, each under the decided entry it sat in. */
function takenBy(
  before: OpenDocument,
  after: OpenDocument,
  decided: readonly RawEntry[],
): Map<RevisionKey, RevisionKey[]> {
  const named = new Set(decided.map((e) => e.key));
  const still = revisionsOf(after).byKey;
  const raw = revisionsOf(before);
  const out = new Map<RevisionKey, RevisionKey[]>();
  for (const e of raw.entries) {
    if (named.has(e.key) || still.has(e.key)) continue;
    const n = raw.named.get(e.part);
    const el = e.elements[0]?.el ?? -1;
    const holder =
      decided.find(
        (d) =>
          d.part === e.part && n !== undefined && d.elements.some((x) => encloses(n, x.el, el)),
      ) ?? decided[0];
    if (holder !== undefined) out.set(holder.key, [...(out.get(holder.key) ?? []), e.key]);
  }
  return out;
}

/** True when element `outer`, or the row or cell its mark belongs to, holds token `inner`. */
function encloses(n: Named, outer: number, inner: number): boolean {
  let box = outer;
  const up = n.name[n.t.parent[outer] ?? -1] ?? "";
  if (up === "w:trPr" || up === "w:tcPr") box = n.t.parent[n.t.parent[outer] ?? -1] ?? outer;
  for (let a = n.t.parent[inner] ?? -1; a !== -1; a = n.t.parent[a] ?? -1)
    if (a === box) return true;
  return false;
}

/** Joins the halves of each undecided split revision that the decision left side by side (rejoin.ts). */
function rejoinPass(pass: Pass, entries: readonly RawEntry[]): void {
  for (const part of new Set(entries.filter((e) => e.elements.length > 1).map((e) => e.part))) {
    const n = named(pass.doc, part);
    const splices = rejoinSplices(
      n,
      entries.filter((e) => e.part === part),
    );
    if (splices.length > 0) pass.doc = write(pass.doc, part, spliceXml(n.t.source, splices));
  }
}

/** Joins, in each paragraph with seams (by its order before the decision), the runs that the changes parted. */
function joinPass(pass: Pass, seams: ReadonlyMap<PartName, ReadonlyMap<number, Seams>>): void {
  for (const [part, by] of seams) {
    if (by.size === 0) continue;
    const n = named(pass.doc, part);
    const at = new Map([...ordinals(n, "w:p")].map(([token, o]) => [o, token] as const));
    const splices = [...by].flatMap(([old, s]) => {
      const p = at.get(pass.survivors.get(part)?.now("w:p", old) ?? -1);
      return p === undefined ? [] : joinedRuns(n, p, s);
    });
    if (splices.length > 0) pass.doc = write(pass.doc, part, spliceXml(n.t.source, splices));
  }
}

/**
 * Decides the revisions these keys name, in every story. A key the document does not hold is left out. A revision
 * whose shape no decision may touch is refused, typed, and nothing is written. Runs of one look that accepted changes
 * parted are one run again, so a direct save and a tracked one accepted are the same bytes.
 */
export function decideRevisions(
  state: DocState,
  keys: readonly RevisionKey[],
  choice: ReviewChoice,
): Decided {
  const raw = revisionsOf(state.doc);
  const asked = new Set(keys.flatMap((k) => raw.byKey.get(k) ?? []));
  const decided = raw.entries.filter((e) => asked.has(e));
  const shaped = decided.find((e) => e.shape !== null);
  if (shaped !== undefined && shaped.shape !== null)
    return { ok: false, key: shaped.key, shape: shaped.shape };
  if (decided.length === 0) return { ok: true, state, decided, taken: new Map(), raised: new Map() };
  const pass: Pass = { doc: state.doc, survivors: new Map() };
  const byPart = Map.groupBy(
    decided.flatMap((e) => e.elements.map((found): Target => ({ found, choice }))),
    (t) => t.found.part,
  );
  const rewrites = new Map<PartName, readonly string[]>();
  const refs = referencedNotes(state.doc);
  const comments = commentsBefore(state.doc);
  const emptiedBy = new Map<PartName, Emptied>();
  const seams = new Map<PartName, ReadonlyMap<number, Seams>>();
  for (const [part, targets] of choice === "accept" ? byPart : []) {
    const n = raw.named.get(part);
    const els = targets.map((x) => x.found.el);
    if (n !== undefined) seams.set(part, seamsOf(n, els));
  }
  for (const [part, targets] of byPart)
    rewrites.set(part, firstPass(pass, part, targets, emptiedBy));
  for (const [part, list] of rewrites) rewritesPass(pass, part, list);
  const raised = raisePass(pass, choice === "accept" ? joinedAnew(raw, decided) : []);
  for (const [part, flags] of emptiedBy) wrapperPass(pass, part, flags, write);
  notePass(pass, refs, write);
  commentPass(pass, comments, write);
  rejoinPass(
    pass,
    raw.entries.filter((e) => !asked.has(e)),
  );
  joinPass(pass, seams);
  const label = `review:${choice}:${decided.map((e) => e.key).join(",")}`;
  const next = { doc: pass.doc, anchors: remap(state, pass.doc, pass.survivors, label) };
  return { ok: true, state: next, decided, taken: takenBy(state.doc, pass.doc, decided), raised };
}

/**
 * Accepts the revisions with these keys, in every story. Keys the document does not hold are ignored, and so is the
 * whole call when one names a revision whose shape no decision may touch: decideRevisions says which.
 */
export function acceptRevisions(state: DocState, keys: readonly RevisionKey[]): DocState {
  const d = decideRevisions(state, keys, "accept");
  return d.ok ? d.state : state;
}

/** Rejects the revisions with these keys, in every story, as acceptRevisions accepts them. */
export function rejectRevisions(state: DocState, keys: readonly RevisionKey[]): DocState {
  const d = decideRevisions(state, keys, "reject");
  return d.ok ? d.state : state;
}
