// A table's rows and columns run apart from the text ops, so a replay never splices a cell's words and its row in one
// plan. A tool's call holds one phase's ops; a typed batch or a replay may hold several, and then each phase runs its
// ops in runs of consecutive op ids, so every op keeps its id and the anchors it mints. Phase 2 refuses a slide the
// batch deletes while another phase edits it. The effect is one against the batch's start.
import type {
  DeckApplied,
  DeckEffect,
  DeckNote,
  DeclaredDeckUnit,
  FitFact,
  FontMetricsSource,
  RefusalReason,
  SessionAttachments,
} from "@agentic-office/contracts";
import type {
  AnchorId,
  DeckOp,
  FileId,
  OpId,
  PartName,
  SlideKey,
  SlideOp,
} from "@agentic-office/types";
import { bindDeckAnchors } from "../../core/anchors/deck-bind.ts";
import { applyDeckLook, type DeckLookOp, type LookImage } from "../../core/deck-ops/look/index.ts";
import { applySlideOps } from "../../core/deck-ops/slides/index.ts";
import { uprightPicture } from "../../core/pictures/upright.ts";
import {
  applyDeckWrites,
  type DeckTextOp,
  type DeckWriteContext,
} from "../../core/deck-write/index.ts";
import { fitFacts } from "../../core/deck-write/fit.ts";
import type { LikeDeck } from "../../core/forms/index.ts";
import { linksOfBoth } from "../../core/deck-write/work.ts";
import type { DeckState } from "../../core/pieces/index.ts";
import { namedBy } from "./resolve.ts";

type Phase = "text" | "pieces" | "look" | "slides";
const PHASE_OF: Readonly<Record<DeckOp["op"], Phase>> = {
  replace_words: "text",
  insert_paragraphs: "text",
  delete_units: "text",
  deck_format_runs: "text",
  set_level: "text",
  move_bullets: "text",
  add_table: "pieces",
  edit_table: "pieces",
  add_shapes: "pieces",
  add_picture: "pieces",
  add_drawing: "pieces",
  chart_data: "text",
  add_chart: "text",
  chart_look: "text",
  replace_picture: "look",
  set_look: "look",
  match: "look",
  set_theme: "look",
  set_file: "look",
  place: "look",
  connect: "look",
  set_footers: "slides",
  add_master_picture: "slides",
  edit_master_piece: "slides",
  set_drawn_picture: "slides",
  set_drawn_words: "slides",
  add_slide: "slides",
  duplicate_slide: "slides",
  move_slide: "slides",
  delete_slide: "slides",
  set_background: "slides",
  hide_slide: "slides",
  unhide_slide: "slides",
  apply_layout: "slides",
  add_placeholder: "slides",
  section_start: "slides",
  section_rename: "slides",
  section_delete: "slides",
};
const ORDER: readonly Phase[] = ["text", "pieces", "look", "slides"];

export interface Numbered {
  readonly op: DeckOp;
  readonly id: OpId;
  /** Its index in the batch, which a refusal names. */
  readonly index: number;
}

/** What one run of one phase gave, in the terms every phase shares. */
export interface RunOutcome {
  readonly phase: Phase;
  readonly next: DeckState;
  readonly effect: DeckEffect;
  readonly words: readonly {
    op: OpId;
    anchor: AnchorId;
    before: string;
    after: string;
    landed: { inserted: number; deleted: number };
  }[];
  readonly made: readonly {
    op: OpId;
    anchor: AnchorId;
    kind: DeckEffect["made"][number]["kind"];
    slide: number;
    label: string;
    from: AnchorId | null;
  }[];
  readonly removedWith: readonly string[];
  readonly said: readonly string[];
  readonly notes: readonly DeckNote[];
  readonly newParts: readonly PartName[];
  /** The look phase's and the slide phase's own facts. */
  readonly look?: Extract<ReturnType<typeof applyDeckLook>, { ok: true }>;
  readonly slides?: Extract<ReturnType<typeof applySlideOps>, { ok: true }>;
  readonly formats?: Extract<ReturnType<typeof applyDeckWrites>, { ok: true }>["formats"];
  /** New and placed pieces with their boxes, from any phase that gives them. */
  readonly pieces?: DeckApplied["pieces"];
}

export interface Composed {
  readonly next: DeckState;
  readonly effect: DeckEffect;
  readonly runs: readonly RunOutcome[];
}

export interface ApplyDeps {
  readonly fonts: FontMetricsSource;
  readonly attachments: SessionAttachments;
  /** The deck this one was made in the look of, for what no layout holds; null for none. */
  readonly like?: () => LikeDeck | null;
  readonly onlyAsked?: true;
  readonly literal?: true;
}

export type ComposeResult =
  | { readonly ok: true; readonly value: Composed }
  | { readonly ok: false; readonly reason: RefusalReason; readonly index: number | null };

/**
 * A batch's ops in phase order, list order kept inside a phase, each with its index in the batch. Numbered in this
 * order, each phase's ops hold consecutive ids, so a phase applies in one call whatever order the agent listed them.
 */
export function phaseSorted(
  ops: readonly DeckOp[],
): { readonly op: DeckOp; readonly index: number }[] {
  return ops
    .map((op, index) => ({ op, index }))
    .sort(
      (x, y) =>
        ORDER.indexOf(PHASE_OF[x.op.op]) - ORDER.indexOf(PHASE_OF[y.op.op]) || x.index - y.index,
    );
}

/** Runs of consecutive ids, in batch order. */
function runsOf(ops: readonly Numbered[]): Numbered[][] {
  const out: Numbered[][] = [];
  for (const n of ops) {
    const last = out.at(-1);
    const prev = last?.at(-1);
    if (last !== undefined && prev !== undefined && prev.id + 1 === n.id) last.push(n);
    else out.push([n]);
  }
  return out;
}

/** Phase 2: a slide the batch deletes while a text or look op of it names a unit on that slide. */
function deletedAndEdited(start: DeckState, ops: readonly Numbered[]): RefusalReason | null {
  const bound = bindDeckAnchors(start.deck, start.anchors);
  const slideOf = (a: AnchorId): SlideKey | null => bound.nodeOf(a)?.slide ?? null;
  for (const d of ops) {
    if (d.op.op !== "delete_slide") continue;
    const gone = slideOf(d.op.slide);
    for (const e of ops) {
      if (PHASE_OF[e.op.op] === "slides") continue;
      const hit = namedBy(e.op).find((n) => gone !== null && slideOf(n.anchor) === gone);
      if (hit !== undefined)
        return { code: "batch_overlap", first: e.index, second: d.index, anchor: hit.anchor };
    }
  }
  return null;
}

async function imagesOf(
  ops: readonly Numbered[],
  attachments: SessionAttachments,
): Promise<Map<FileId, LookImage>> {
  const out = new Map<FileId, LookImage>();
  for (const n of ops) {
    const files =
      n.op.op === "replace_picture"
        ? n.op.targets.map((t) => t.image)
        : n.op.op === "add_picture" || n.op.op === "add_master_picture"
          ? [n.op.image]
          : n.op.op === "set_drawn_picture"
            ? [n.op.image ?? null]
            : n.op.op === "set_background" && n.op.ground !== null && "image" in n.op.ground
              ? [n.op.ground.image]
              : [];
    for (const image of files) {
      if (image === null || out.has(image)) continue;
      const read = await attachments.read(image);
      if (read !== null) out.set(image, { ...read, bytes: uprightPicture(read.bytes) });
    }
  }
  return out;
}

function runOne(
  phase: Phase,
  state: DeckState,
  start: DeckState,
  run: readonly Numbered[],
  ctx: DeckWriteContext,
  images: ReadonlyMap<FileId, LookImage>,
): RunOutcome | { readonly reason: RefusalReason; readonly index: number | null } {
  const at = { ...ctx, firstOp: run[0]?.id ?? ctx.firstOp };
  const indexOf = (i: number | null): number | null =>
    i === null ? null : (run[i]?.index ?? null);
  if (phase === "text" || phase === "pieces") {
    const r = applyDeckWrites(
      state,
      run.map((n) => n.op as DeckTextOp),
      { ...at, images },
    );
    if (!r.ok) return { reason: r.reason, index: indexOf(r.index) };
    return { phase, ...r, formats: r.formats };
  }
  if (phase === "look") {
    const r = applyDeckLook(
      state,
      run.map((n) => n.op as DeckLookOp),
      { ...at, images },
    );
    if (!r.ok) return { reason: r.reason, index: indexOf(r.index) };
    return { phase, ...r, words: [], look: r };
  }
  const r = applySlideOps(
    state,
    run.map((n) => n.op as SlideOp),
    { ...at, images },
    start,
  );
  if (!r.ok) return { reason: r.reason, index: indexOf(r.index) };
  return { phase, ...r, slides: r };
}

/** The last declaration of each unit, in phase order: a later phase's line is the one the draft shows. */
function declaredOf(runs: readonly RunOutcome[]): DeclaredDeckUnit[] {
  const out = new Map<AnchorId, DeclaredDeckUnit>();
  for (const r of runs)
    for (const d of r.effect.declared)
      out.set(d.anchor, { ...d, ...linksOfBoth(out.get(d.anchor), d) });
  return [...out.values()];
}

/** The fit of every piece a run reported, recomputed once against the batch's start. */
function fitOf(
  start: DeckState,
  next: DeckState,
  runs: readonly RunOutcome[],
  fonts: FontMetricsSource,
): FitFact[] {
  const bound = bindDeckAnchors(next.deck, next.anchors);
  const bySlide = new Map<SlideKey, Set<AnchorId>>();
  for (const f of runs.flatMap((r) => r.effect.fit)) {
    const n = bound.nodeOf(f.anchor);
    if (n !== null) bySlide.set(n.slide, (bySlide.get(n.slide) ?? new Set()).add(f.anchor));
  }
  return fitFacts(start, next, bySlide, fonts);
}

export async function composeBatch(
  start: DeckState,
  ops: readonly Numbered[],
  ctx: DeckWriteContext,
  deps: ApplyDeps,
): Promise<ComposeResult> {
  if (ops.length === 0)
    return { ok: false, reason: { code: "no_change", index: 0, why: "empty_batch" }, index: null };
  const clash = deletedAndEdited(start, ops);
  if (clash !== null) return { ok: false, reason: clash, index: null };
  const images = await imagesOf(ops, deps.attachments);
  const runs: RunOutcome[] = [];
  let state = start;
  let used = new Set(ctx.usedParts);
  for (const phase of ORDER)
    for (const run of runsOf(ops.filter((n) => PHASE_OF[n.op.op] === phase))) {
      const r = runOne(phase, state, start, run, { ...ctx, usedParts: used, ...(deps.like === undefined ? {} : { like: deps.like }), ...(deps.onlyAsked === undefined ? {} : { onlyAsked: deps.onlyAsked }), ...(deps.literal === undefined ? {} : { literal: deps.literal }) }, images);
      if (!("phase" in r)) return { ok: false, reason: r.reason, index: r.index };
      runs.push(r);
      state = r.next;
      used = new Set([...used, ...r.newParts]);
    }
  const only = runs.length === 1 ? runs[0] : undefined;
  if (only !== undefined)
    return { ok: true, value: { next: only.next, effect: only.effect, runs } };
  const effect: DeckEffect = {
    format: "pptx",
    declared: declaredOf(runs),
    made: runs.flatMap((r) => r.effect.made),
    removed: runs.flatMap((r) => r.effect.removed),
    slideOrder: runs.at(-1)?.effect.slideOrder ?? [],
    fit: fitOf(start, state, runs, deps.fonts),
    parts: [
      ...new Map(runs.flatMap((r) => r.effect.parts).map((p) => [p.toLowerCase(), p])).values(),
    ],
  };
  return { ok: true, value: { next: state, effect, runs } };
}
