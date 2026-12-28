// Comment plans written: markers in the story that holds the commented text, the comment in its parts, and what the
// batch declares about each, for the anchors and the effect guard. Comments are not revisions, so the mode does not
// change what is written. Ids follow from the base and the operations alone, so a replay writes the same bytes.
import type { ApplyContext, CommentEffect, DocState } from "@agentic-office/contracts";
import type { AnchorId, PartName } from "@agentic-office/types";
import { mintForOp } from "../anchors/mint.ts";
import type { CharSeg, TextSeg } from "../ops/layout.ts";
import { commentText } from "../projection/blocks.ts";
import { revisionsOf } from "../revisions/registry/index.ts";
import { idFloor, RevisionIds, splitFormatsNumbered } from "../revisions/write/index.ts";
import { rejoinSplices } from "../revisions/write/rejoin.ts";
import { rewriteRun, type RunWork } from "../revisions/write/runs.ts";
import { reopenTags, wAt } from "../revisions/write/xml.ts";
import {
  attr,
  children,
  nameElements,
  type CommentInfo,
  type Named,
  type WDoc,
} from "../wml/index.ts";
import { elementRange, spliceXml, tokenizeXml, type XmlSplice } from "../xml/index.ts";
import { definitionEdits } from "../styles/define.ts";
import { endsAfterDeletion } from "./end-after.ts";
import { DURABLE_LIMIT, HexIds, PARA_LIMIT, usedIds } from "./ids.ts";
import { commentLook, initialsOf } from "./look.ts";
import { keptStart, type KeptStart } from "./visible.ts";
import { NS } from "./names.ts";
import { commentPartEdits, type MarkedComment, type NewComment, type PartText, type RewordedComment } from "./parts.ts";
import type { AddPlan, CommentPlan, ReplyPlan, ResolvePlan, RewordPlan, UnthreadPlan } from "./resolve.ts";
import { threadOf } from "./threads.ts";

type Role = "start" | "end" | "endOnly" | "ref";

interface StoryWork {
  readonly n: Named;
  readonly works: Map<number, RunWork>;
  readonly offsets: XmlSplice[];
  readonly segs: Map<number, TextSeg | CharSeg>;
  /** A deleted thread's markers came out of it, which may leave the halves of a split revision side by side. */
  unthreaded: boolean;
}

interface Writer {
  readonly state: DocState;
  readonly wdoc: WDoc;
  readonly ctx: ApplyContext;
  readonly issued: Set<AnchorId>;
  next: number;
  readonly para: HexIds;
  readonly durable: HexIds;
  readonly stories: Map<PartName, StoryWork>;
  readonly added: NewComment[];
  /** The thread each new reply joins, by the reply's id. */
  readonly replyRoot: Map<string, string>;
  /** Threads this batch resolves or opens again: a reply to one is as it is then, written before or after. */
  readonly resolving: Map<string, boolean>;
  readonly marked: Map<string, MarkedComment>;
  readonly effect: CommentEffect[];
  /** The base comments deleted threads take (writeUnthread). */
  readonly gone: CommentInfo[];
  readonly reworded: RewordedComment[];
  /** The comments this batch adds, and the threads it replies to: their ends move out of a deletion (end-after.ts). */
  readonly touched: Set<string>;
}

/** A marker's markup, in the WordprocessingML prefix of the paragraph it goes in. */
function markerXml(role: Role, id: string, n: Named, at: number): string {
  const w = wAt(n.t, at);
  const el = (local: string): string => w.el(local);
  const colon = el("p").indexOf(":");
  const a =
    colon < 0
      ? (local: string) => ` xmlns:wc="${NS.w}" wc:${local}="${id}"`
      : (local: string) => ` ${el(local)}="${id}"`;
  const start = `<${el("commentRangeStart")}${a("id")}/>`;
  const end = `<${el("commentRangeEnd")}${a("id")}/>`;
  const ref = `<${el("r")}><${el("commentReference")}${a("id")}/></${el("r")}>`;
  return { start, end: `${end}${ref}`, endOnly: end, ref }[role];
}

function storyOf(w: Writer, part: PartName): StoryWork {
  let s = w.stories.get(part);
  if (s === undefined) {
    const n = w.wdoc.stories.find((x) => x.part === part)?.named;
    if (n === undefined) throw new RangeError(`no story is written in ${part}`);
    s = { n, works: new Map(), offsets: [], segs: new Map(), unthreaded: false };
    w.stories.set(part, s);
  }
  return s;
}

/** The paraId a comment of the base goes by, given one when its last paragraph has none. */
function paraIdOf(w: Writer, c: CommentInfo, seed: string): string {
  if (c.paraId !== "") return c.paraId;
  const had = w.marked.get(c.id);
  if (had !== undefined) return had.paraId;
  const paraId = w.para.next(seed);
  const last = c.blocks.at(-1)?.at ?? null;
  w.marked.set(c.id, { paraId, addParaIdAt: last, parent: null, done: null });
  return paraId;
}

function newComment(w: Writer, plan: AddPlan | ReplyPlan, parent: string | null, done: boolean) {
  const id = String(++w.next);
  const seed = `${w.ctx.proposal}:${plan.op}`;
  const by = w.ctx.policy.commentsBy;
  const c: NewComment = {
    id,
    author: by ?? w.ctx.stamp.author,
    initials: initialsOf(by === undefined ? w.ctx.actor : { kind: "person", author: by }),
    date: w.ctx.stamp.date,
    text: plan.text,
    paraId: w.para.next(`${seed}:para`),
    durableId: w.durable.next(`${seed}:durable`),
    parent,
    done,
  };
  w.added.push(c);
  w.touched.add(id);
  const block = mintForOp(w.ctx.proposal, plan.op, 0, w.issued);
  w.issued.add(block);
  const action = plan.k;
  w.effect.push({ op: plan.op, action, on: plan.target.anchor, id, block, text: plan.text });
  return id;
}

function writeAdd(w: Writer, plan: AddPlan): void {
  const id = newComment(w, plan, null, false);
  const s = storyOf(w, plan.part);
  const { source } = plan.target.block;
  const at = source.k === "p" || source.k === "object" ? source.para.at : 0;
  for (const seg of plan.layout.segments)
    if (seg.k === "text" || seg.k === "char") s.segs.set(seg.leaf.el, seg);
  for (const seg of plan.segs ?? []) s.segs.set(seg.leaf.el, seg);
  for (const m of plan.markers) {
    const marker = markerXml((m.k === "offset" ? m.xml : m.insert.xml) as Role, id, s.n, at);
    const xml =
      m.around === undefined
        ? marker
        : `${m.around.close}${marker}${reopenTags(s.n.t, m.around.chain, () => ++w.next)}`;
    if (m.k === "offset") s.offsets.push({ from: m.offset, to: m.offset, text: xml });
    else {
      const work = s.works.get(m.run) ?? { run: m.run, dels: [], inserts: [] };
      work.inserts.push({ ...m.insert, xml });
      s.works.set(m.run, work);
    }
  }
}

/** The first element of a story part with this name and w:id, or -1. */
function marker(n: Named, name: string, id: string): number {
  for (let i = 0; i < n.t.count; i++)
    if (n.name[i] === name && attr(n, i, "w", "id") === id) return i;
  return -1;
}

/** The last of the thread's markers of one kind: a reply goes after the thread's last comment. */
function lastMarker(n: Named, name: string, ids: readonly string[]): number {
  return Math.max(-1, ...ids.map((id) => marker(n, name, id)));
}

/**
 * The thread's start markers moved before the kept words with the reply's start, Word drawing the thread there; with
 * `ends`, its end markers moved after the kept words that follow, with the reply's end.
 */
function moveThread(s: StoryWork, kept: KeptStart, id: string): void {
  const n = s.n;
  const marks = kept.starts.map((m) => elementRange(n.t, m));
  for (const m of marks) s.offsets.push({ ...m, text: "" });
  const moved = marks.map((m) => n.t.source.slice(m.from, m.to)).join("");
  const range = elementRange(n.t, kept.run);
  const at = kept.ends === true ? range.to : range.from;
  const role = kept.ends === true ? "endOnly" : "start";
  s.offsets.push({ from: at, to: at, text: `${moved}${markerXml(role, id, n, kept.run)}` });
}

/** A reply's markers sit right after its thread's own, so it is listed where the thread is, after its replies. */
function writeReply(w: Writer, plan: ReplyPlan): boolean {
  const root = plan.root;
  const parent = paraIdOf(w, root, `${w.ctx.proposal}:${plan.op}:parent`);
  const ids = threadOf(w.wdoc, root.id).map((c) => c.id);
  for (const x of ids) w.touched.add(x);
  const id = newComment(w, plan, parent, w.resolving.get(root.id) ?? root.resolved);
  w.replyRoot.set(id, root.id);
  const s = storyOf(w, plan.part);
  const n = s.n;
  const start = lastMarker(n, "w:commentRangeStart", ids);
  const end = lastMarker(n, "w:commentRangeEnd", ids);
  const ref = lastMarker(n, "w:commentReference", ids);
  const run = ref >= 0 && n.name[n.t.parent[ref] ?? -1] === "w:r" ? (n.t.parent[ref] ?? ref) : ref;
  const after = (el: number, role: Role): void => {
    const offset = elementRange(n.t, el).to;
    s.offsets.push({ from: offset, to: offset, text: markerXml(role, id, n, el) });
  };
  const kept = keptStart(n, ids);
  if (kept !== null && (kept.ends === true ? start : end) >= 0) {
    moveThread(s, kept, id);
    after(kept.ends === true ? start : end, kept.ends === true ? "start" : "endOnly");
  } else if (start >= 0 && end >= 0) {
    after(start, "start");
    after(end, "endOnly");
  }
  const refAt = kept?.ends === true ? kept.run : run >= 0 ? run : end >= 0 ? end : start;
  if (refAt < 0) return false;
  after(refAt, "ref");
  return true;
}

function writeResolve(w: Writer, plan: ResolvePlan): void {
  const { done } = plan;
  w.resolving.set(plan.root.id, done);
  w.added.forEach((c, k) => {
    if (w.replyRoot.get(c.id) === plan.root.id) w.added[k] = { ...c, done };
  });
  for (const c of plan.thread) {
    const paraId = paraIdOf(w, c, `${w.ctx.proposal}:${plan.op}:${c.id}`);
    const had = w.marked.get(c.id);
    const parentInfo = c.replyTo === null ? undefined : w.wdoc.comments.get(c.replyTo);
    const parent =
      had?.parent ??
      (parentInfo === undefined || parentInfo.paraId === "" ? null : parentInfo.paraId);
    w.marked.set(c.id, { paraId, addParaIdAt: had?.addParaIdAt ?? null, parent, done });
  }
  w.effect.push({
    op: plan.op,
    action: done ? "resolve" : "reopen",
    on: plan.target.anchor,
    id: plan.root.id,
    block: null,
    text: commentText(w.wdoc, plan.root.id),
  });
}

const MARKERS = new Set(["w:commentRangeStart", "w:commentRangeEnd", "w:commentReference"]);

/** A comment reference's run when the run holds nothing else but its properties, else the reference alone. */
function referenceSpan(n: Named, el: number): number {
  const run = n.t.parent[el] ?? -1;
  if (n.name[run] !== "w:r") return el;
  return children(n, run).every((c) => c === el || n.name[c] === "w:rPr") ? run : el;
}

/** A deleted thread's markers taken out of every story but the comments', and its comments out of their parts. */
function writeUnthread(w: Writer, plan: UnthreadPlan): void {
  const ids = new Set(plan.thread.map((c) => c.id));
  for (const story of w.wdoc.stories) {
    if (story.scope === "cmt") continue;
    const n = story.named;
    const hits: number[] = [];
    for (let i = 0; i < n.t.count; i++)
      if (MARKERS.has(n.name[i] ?? "") && ids.has(attr(n, i, "w", "id") ?? "")) hits.push(i);
    if (hits.length === 0) continue;
    const s = storyOf(w, story.part);
    s.unthreaded = true;
    for (const el of hits) {
      const at = n.name[el] === "w:commentReference" ? referenceSpan(n, el) : el;
      s.offsets.push({ ...elementRange(n.t, at), text: "" });
    }
  }
  w.gone.push(...plan.thread);
  w.effect.push({
    op: plan.op,
    action: "delete",
    on: plan.target.anchor,
    id: plan.root.id,
    block: null,
    text: commentText(w.wdoc, plan.root.id),
    gone: plan.blocks,
  });
}

function writeReword(w: Writer, { op, target, comment, text, blocks }: RewordPlan): void {
  w.reworded.push({ paras: comment.blocks.map((p) => p.at), text });
  const block = blocks.at(-1) ?? null;
  w.effect.push({ op, action: "reword", on: target.anchor, id: comment.id, block, text, gone: blocks.slice(0, -1) });
}

export type CommentsWritten =
  | { readonly ok: true; readonly edits: PartText[]; readonly effect: CommentEffect[] }
  | { readonly ok: false; readonly id: string };

/**
 * A part's text with the halves of each split revision that a deleted thread's markers alone kept apart joined again
 * (revisions/write/rejoin.ts): else they read as two changes, and a decision of the one change the agent saw takes
 * only its first half.
 */
function rejoined(w: Writer, part: PartName, text: string): string {
  const tokens = tokenizeXml(text);
  if (!tokens.ok) throw new RangeError(`${part} no longer reads: ${tokens.fault.detail}`);
  const entries = revisionsOf(w.state.doc).entries.filter((e) => e.part === part);
  const splices = rejoinSplices(nameElements(tokens.tokens), entries);
  return splices.length === 0 ? text : spliceXml(text, splices);
}

function storyEdits(w: Writer): PartText[] {
  const ids = new RevisionIds(0);
  return [...w.stories].map(([part, s]) => {
    const runs = [...s.works.values()].map((work) => {
      const range = elementRange(s.n.t, work.run);
      const text = rewriteRun(s.n, wAt(s.n.t, work.run), work, s.segs, ids, w.ctx.stamp);
      return { from: range.from, to: range.to, text };
    });
    const was = s.n.t.source;
    const text = splitFormatsNumbered(was, spliceXml(was, [...s.offsets, ...runs]), () => ++w.next);
    const joined = s.unthreaded ? rejoined(w, part, text) : text;
    return {
      part,
      text: endsAfterDeletion(
        joined,
        (id) => w.touched.has(id),
        w.ctx.stamp,
        () => ++w.next,
      ),
    };
  });
}

/** The edits that write the plans, in plan order. */
export function writeComments(
  state: DocState,
  wdoc: WDoc,
  plans: readonly CommentPlan[],
  ctx: ApplyContext,
  issued: Set<AnchorId>,
): CommentsWritten {
  const used = usedIds(state.doc);
  const w: Writer = {
    state,
    wdoc,
    ctx,
    issued,
    next: idFloor(state.doc, ctx.floor),
    para: new HexIds(used.para, PARA_LIMIT),
    durable: new HexIds(used.durable, DURABLE_LIMIT),
    stories: new Map(),
    added: [],
    replyRoot: new Map(),
    resolving: new Map(),
    marked: new Map(),
    effect: [],
    gone: [],
    reworded: [],
    touched: new Set(),
  };
  for (const plan of plans) {
    if (plan.k === "add") writeAdd(w, plan);
    else if (plan.k === "resolve") writeResolve(w, plan);
    else if (plan.k === "unthread") writeUnthread(w, plan);
    else if (plan.k === "reword") writeReword(w, plan);
    else if (!writeReply(w, plan)) return { ok: false, id: `no marker of cmt:${plan.root.id}` };
  }
  try {
    const { look, defs } = commentLook(state.doc, wdoc.sheet);
    const styles =
      w.added.length === 0 || defs.length === 0 ? null : definitionEdits(state.doc, defs);
    if (styles !== null && !styles.ok) return { ok: false, id: styles.id };
    const work = { added: w.added, marked: [...w.marked.values()], look, gone: w.gone, reworded: w.reworded };
    // A part that only lost a deleted thread's markers needs no relationship to the comments part.
    const marking = new Set(
      plans.flatMap((p) => (p.k === "add" || p.k === "reply" ? [p.part] : [])),
    );
    const parts = commentPartEdits(
      state.doc,
      work,
      [...w.stories.keys()].filter((p) => marking.has(p)),
    );
    return {
      ok: true,
      edits: [...storyEdits(w), ...parts, ...(styles?.edits ?? [])],
      effect: w.effect,
    };
  } catch (error) {
    if (!(error instanceof RangeError)) throw error;
    return { ok: false, id: `splices ${error.message}` };
  }
}
