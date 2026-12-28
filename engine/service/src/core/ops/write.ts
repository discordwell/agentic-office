// A planned batch written: splices for every part it changes, in operation order, with revision ids above every id
// in the package and new anchors minted by operation, so the same batch on the same draft writes the same bytes.
// What the batch did is declared from the plans, whose word regions agree with their operations' expect and
// replace (replace.ts), for the effect guard to check.
import type {
  ApplyContext,
  DocState,
  OpEffect,
  OpenDocument,
  RefusalReason,
} from "@agentic-office/contracts";
import type { OpId, PartName, RevisionKey } from "@agentic-office/types";
import { issuedBy, mintForOp } from "../anchors/mint.ts";
import type { CommentPlan } from "../comments/resolve.ts";
import { writeComments } from "../comments/write.ts";
import { ConstructState, linkedParagraphs, withPictures, writeConstructs } from "../constructs/index.ts";
import { replaceParts, type PartEdit } from "../opc/index.ts";
import { deletedParagraph } from "../revisions/write/runs.ts";
import {
  afterMoved,
  endsContainer,
  idFloor,
  movedAway,
  newParagraphs,
  heldSplices,
  paragraphSplices,
  RevisionIds,
  splitFormatsNumbered,
  withMark,
} from "../revisions/write/index.ts";
import { definitionEdits } from "../styles/define.ts";
import type { WDoc } from "../wml/index.ts";
import { elementRange, spliceXml } from "../xml/index.ts";
import { writeJoined } from "./breaks.ts";
import { writeContents } from "./contents.ts";
import { markSplices } from "./contents-written.ts";
import { controlXml } from "./new-contents.ts";
import { applyRegions } from "./diff.ts";
import type { DeletePlan } from "./delete.ts";
import { definesOf } from "./field-copy.ts";
import { showsAlone, withBreak, withSectPr } from "./held-break.ts";
import type { InsertPlan } from "./insert.ts";
import type { FormatPlan } from "./format-plan.ts";
import { isConstruct, type Plan } from "./plan.ts";
import { placeSaid } from "./place.ts";
import type { ReplacePlan } from "./replace.ts";
import { writeSection } from "./section.ts";
import { writeSectionBreaks } from "./section-breaks.ts";
import { wAt } from "../revisions/write/xml.ts";
import { ownBy } from "./targets.ts";
import { storiesGo } from "./stories-gone.ts";
import { writeTableDrops } from "./table-drops.ts";
import { writeTableRowsChange } from "./table-rows-change.ts";
import { writeTableFormat, writeTableInsert } from "./table-write.ts";
import { writeSpans } from "./table-spans.ts";
import { writeItem } from "./item.ts";
import { writeRowMove } from "./row-move.ts";
import { writeTableMove } from "./table-move.ts";
import { writeFormats } from "./write-format.ts";
import { movesOf } from "./whole-moves.ts";
import { markFor, movedName, partOf, type Writer } from "./writer.ts";

export type Written =
  | {
      readonly ok: true;
      readonly doc: OpenDocument;
      readonly effect: OpEffect;
      readonly perOp: ReadonlyMap<OpId, readonly RevisionKey[]>;
      /** Blocks the tracked draft still shows that accepting it removes: a deleted column's cells. */
      readonly directDeleted?: OpEffect["deleted"];
    }
  | { readonly ok: false; readonly reason: RefusalReason };

function writeReplace(w: Writer, wdoc: WDoc, plan: ReplacePlan, all: readonly Plan[]): void {
  if (plan.joined !== undefined) {
    writeJoined(w, wdoc, plan, plan.joined);
    return;
  }
  const same = all.filter(
    (p): p is ReplacePlan => p.k === "replace" && p.target.anchor === plan.target.anchor,
  );
  const regions = same.flatMap((p) => p.regions).sort((a, b) => a.from - b.from || a.to - b.to);
  const after = applyRegions(plan.layout.text, regions);
  // A paragraph with no words that holds a section's break shows the break alone.
  if (after === "" && plan.paragraphs === undefined && plan.para.sect >= 0) w.effect.deleted.push({ op: plan.op, anchor: plan.target.anchor, text: plan.layout.text });
  else
    w.effect.changed.push({
      op: plan.op,
      anchor: plan.target.anchor,
      before: plan.layout.text,
      after: plan.paragraphs?.[0] ?? after,
    });
  // A replacement whose new text holds paragraph breaks leaves new blocks after this one (plan.ts keeps it alone).
  let prior = plan.target.anchor;
  (plan.paragraphs ?? []).slice(1).forEach((text, k) => {
    const anchor = mintForOp(w.ctx.proposal, plan.op, k, w.issued);
    w.issued.add(anchor);
    w.effect.inserted.push({ op: plan.op, anchor, afterAnchor: prior, text });
    prior = anchor;
  });
  if (w.written.has(plan.target.anchor)) return;
  w.written.add(plan.target.anchor);
  const name = plan.target.story.story.part;
  const part = partOf(w, wdoc, name);
  const move = movedName(w, name, plan.para.at);
  if (move !== undefined) {
    const el = wAt(part.n.t, plan.para.at);
    part.splices.push(...movedAway(part.n, plan.para.at, move, el, w.ids, w.ctx.stamp, true));
    return;
  }
  const copies = new Map(same.flatMap((p) => [...(p.copies ?? [])]));
  const edit = {
    n: part.n,
    para: plan.para,
    layout: plan.layout,
    regions,
    own: ownBy(w.ctx.stamp),
    copies,
    direct: w.ctx.mode === "direct",
  };
  part.splices.push(
    ...(heldSplices(edit, w.ids, w.ctx.stamp) ?? paragraphSplices(edit, w.ids, w.ctx.stamp)),
  );
}

function writeInsert(
  w: Writer,
  wdoc: WDoc,
  plan: InsertPlan,
  breaks: ReadonlyMap<string, string>,
): void {
  const part = partOf(w, wdoc, plan.part);
  const t = part.n.t;
  const at =
    plan.where === "after" ? afterMoved(part.n, plan.element) : (t.start[plan.element] ?? 0);
  const { holds } = plan;
  const alone = holds !== undefined && showsAlone(plan.blocks.at(-1));
  const splits =
    plan.where === "after" &&
    plan.ends !== false &&
    part.n.name[plan.element] === "w:p" &&
    (holds !== undefined || endsContainer(part.n, plan.element));
  const endOf = splits && !alone ? plan.element : null;
  if (endOf !== null) markFor(w, plan.part, endOf, "ins", plan.op);
  const minted = plan.blocks.map((b, k) => {
    const anchor = mintForOp(w.ctx.proposal, plan.op, k, w.issued);
    w.issued.add(anchor);
    w.effect.inserted.push({
      op: plan.op,
      anchor,
      afterAnchor: plan.afterAnchor,
      text: b.text,
      ...placeSaid({ after: plan.afterAnchor, into: plan.into ?? null, ...(plan.top === undefined ? {} : { top: plan.top }) }),
      ...(b.section === undefined ? {} : { kind: "section_mark" as const }),
      ...(b.control === undefined ? {} : { kind: "opaque" as const }),
    });
    return anchor;
  });
  const last = minted.at(-1);
  const place = (blocks: readonly string[]): void => {
    const text =
      holds === undefined || last === undefined
        ? blocks.join("")
        : withBreak(w, part, { ...plan, holds }, blocks, last, alone);
    part.splices.push({ from: at, to: at, text });
  };
  const likes = plan.blocks.map((b) =>
    b.style === undefined
      ? (b.like?.at ?? null)
      : { style: b.style, ...(b.look === undefined ? {} : { look: b.look }) },
  );
  const texts = plan.blocks.map((b) => b.text);
  const moves = plan.blocks.map((b) =>
    b.runs === "own" && b.like !== null ? movedName(w, plan.part, b.like.at) : undefined,
  );
  if (plan.section !== undefined) {
    // One paragraph at a time, so a section break's takes its section properties (section-breaks.ts).
    const el = wAt(part.n.t, plan.element);
    const xml = plan.blocks.map((b, k) => {
      const one = newParagraphs(
        part.n,
        plan.element,
        [likes[k] ?? null],
        [b.text],
        w.ids,
        w.ctx.stamp,
        k === plan.blocks.length - 1 ? endOf : null,
        [b.runs],
        [b.copies],
        [moves[k]],
      );
      const sectPr = breaks.get(`${plan.index}|${k}`);
      return sectPr === undefined ? one : withSectPr(one, sectPr, el);
    });
    place(xml);
    return;
  }
  const { links, element } = plan;
  for (const m of plan.marks ?? []) part.splices.push(...markSplices(part.n, m, w.ids));
  const put = (from: number, to: number): string => {
    const control = plan.blocks[from]?.control;
    if (control !== undefined) return controlXml(wAt(t, element), control, { ids: w.ids, stamp: w.ctx.stamp, tracked: w.ctx.mode === "tracked" });
    const [ends, some] = [to === texts.length ? endOf : null, links?.slice(from, to) ?? []];
    const [as, words] = [likes.slice(from, to), texts.slice(from, to)];
    return some.some((l) => l.length > 0) && w.constructs !== null
      ? linkedParagraphs(w.constructs, plan.part, part.n, element, as, words, some, ends)
      : newParagraphs(
          part.n,
          element,
          as,
          words,
          w.ids,
          w.ctx.stamp,
          ends,
          plan.blocks.slice(from, to).map((b) => b.runs),
          plan.blocks.slice(from, to).map((b) => b.copies),
          moves.slice(from, to),
          plan.blocks.slice(from, to).map((b) => b.markup),
        );
  };
  // A paragraph moved here is written on its own, since the writer of new links writes every paragraph's words anew.
  const own = plan.blocks.flatMap((b, k) => (typeof b.runs === "string" || b.control !== undefined ? [k, k + 1] : []));
  const lone = holds === undefined ? [] : [texts.length - 1];
  const cuts = [...new Set([0, ...own, ...lone, texts.length])].sort((a, b) => a - b);
  const xml = cuts.slice(1).map((to, k) => put(cuts[k] ?? 0, to));
  place(xml);
}

/** Each paragraph once: a section break's and its text's targets share one, and a control's go with it. */
function writeDelete(w: Writer, wdoc: WDoc, plan: DeletePlan): void {
  const done = new Set<string>();
  for (const target of plan.targets) {
    w.effect.deleted.push({ op: plan.op, anchor: target.target.anchor, text: target.text });
    const name = target.target.story.story.part;
    const part = partOf(w, wdoc, name);
    if (target.carry !== undefined) {
      const into = target.carry.into;
      part.splices.push({ from: target.carry.at, to: target.carry.at, text: target.carry.xml });
      // The section break that takes the references changes: the scope check reads its paragraph's properties.
      const story = target.target.story;
      const k = story.story.blocks.findIndex(
        (b) => b.source.k === "sect" && b.source.para.sect === into,
      );
      const anchor = story.anchors[k];
      if (anchor !== undefined)
        w.effect.changed.push({ op: plan.op, anchor, before: "", after: "" });
    }
    for (const para of [target.para, ...(target.more ?? [])]) {
      const at = para.at;
      if (done.has(`${name}|${at}`)) continue;
      done.add(`${name}|${at}`);
      const move = movedName(w, name, at);
      if (move !== undefined) {
        const el = wAt(part.n.t, at);
        part.splices.push(...movedAway(part.n, at, move, el, w.ids, w.ctx.stamp));
        markFor(w, name, at, "moveFrom", plan.op);
        continue;
      }
      const gone = deletedParagraph(part.n, at, w.ids, w.ctx.stamp);
      const mark = para.mark;
      // A paragraph the turn inserted goes whole, as does a direct container's last that may (delete.ts goesWhole);
      // a mark another author deleted stays theirs.
      const whole = target.whole === true || (gone.own && mark?.kind === "ins" && ownBy(w.ctx.stamp)(mark));
      storiesGo(w, plan.op, target.stories ?? [], whole);
      if (whole) part.splices.push({ ...elementRange(part.n.t, at), text: "" });
      else {
        part.splices.push(...gone.splices);
        if (mark?.kind !== "del") markFor(w, name, at, "del", plan.op);
      }
    }
  }
}

const isComment = (p: Plan): p is CommentPlan =>
  p.k === "add" || p.k === "reply" || p.k === "resolve" || p.k === "unthread" || p.k === "reword";

/** A batch of comment writes (plan.ts keeps them apart from text changes): no revisions, only comment effects. */
function writeCommentPlans(
  state: DocState,
  wdoc: WDoc,
  plans: readonly CommentPlan[],
  ctx: ApplyContext,
): Written {
  const written = writeComments(state, wdoc, plans, ctx, issuedBy(state.anchors));
  const fault = (id: string): Written => ({
    ok: false,
    reason: { code: "core_fault", guard: "post_write_check", id },
  });
  if (!written.ok) return fault(written.id);
  const r = replaceParts(state.doc, written.edits);
  if (!r.ok) return fault(`${r.refusal.reason}: ${r.refusal.detail}`);
  const effect: OpEffect = {
    changed: [],
    inserted: [],
    deleted: [],
    revisions: [],
    comments: written.effect,
    formatted: [],
    constructs: [],
    parts: written.edits.map((e) => e.part),
  };
  return { ok: true, doc: r.doc, effect, perOp: new Map(plans.map((p) => [p.op, []])) };
}

/** Each text and table plan written, its revisions recorded by op; a table writer's RangeError is a core fault. */
function writeEach(
  w: Writer,
  wdoc: WDoc,
  plans: readonly Plan[],
  perOp: Map<OpId, RevisionKey[]>,
): RefusalReason | null {
  let breaks: ReadonlyMap<string, string> = new Map();
  try {
    for (const plan of plans) {
      if (plan.k === "format") continue;
      const before = w.ids.keys.length;
      // The batch's new section breaks are written together, with the first insert that holds one (section-breaks.ts).
      if (plan.k === "insert" && plan.section !== undefined && breaks.size === 0)
        breaks = writeSectionBreaks(
          w,
          wdoc,
          plans.filter((p): p is InsertPlan => p.k === "insert"),
        );
      if (plan.k === "replace") writeReplace(w, wdoc, plan, plans);
      else if (plan.k === "insert") writeInsert(w, wdoc, plan, breaks);
      else if (plan.k === "delete") {
        writeDelete(w, wdoc, plan);
        writeTableDrops(w, wdoc, plan.tables ?? [], plan.op);
      } else if (plan.k === "rows" || plan.k === "columns" || plan.k === "table")
        writeTableInsert(w, wdoc, plan);
      else if (plan.k === "tablemove") writeTableMove(w, wdoc, plan);
      else if (plan.k === "rowmove") writeRowMove(w, wdoc, plan);
      else if (plan.k === "tablefmt") {
        writeTableFormat(w, wdoc, plan);
        writeSpans(w, wdoc, plan);
      } else if (plan.k === "section") writeSection(w, wdoc, plan);
      else if (plan.k === "contents") writeContents(w, wdoc, plan);
      else if (plan.k === "item") writeItem(w, wdoc, plan);
      perOp.set(plan.op, [...(perOp.get(plan.op) ?? []), ...w.ids.keys.slice(before)]);
    }
    for (const plan of plans) if (plan.k === "tablefmt") writeTableRowsChange(w, wdoc, plan, perOp);
  } catch (error) {
    if (!(error instanceof RangeError)) throw error;
    return { code: "core_fault", guard: "post_write_check", id: `table ${error.message}` };
  }
  return null;
}

export function writePlans(
  state: DocState,
  wdoc: WDoc,
  given: readonly Plan[],
  ctx: ApplyContext,
): Written {
  const comments = given.filter(isComment);
  if (comments.length > 0) return writeCommentPlans(state, wdoc, comments, ctx);
  const floor = idFloor(state.doc, ctx.floor);
  const w: Writer = {
    ctx,
    ids: new RevisionIds(floor),
    issued: issuedBy(state.anchors),
    parts: new Map(),
    effect: {
      changed: [],
      inserted: [],
      deleted: [],
      revisions: [],
      reshaped: [],
      comments: [],
      formatted: [],
      constructs: [],
      copied: [],
      made: [],
      breaks: [],
      parts: [],
    },
    written: new Set(),
    marks: new Map(),
    moves: movesOf(wdoc, given, floor),
    directDeleted: [],
    constructs: null,
  };
  w.constructs = new ConstructState({
    state,
    wdoc,
    ctx,
    ids: w.ids,
    issued: w.issued,
    part: (name) => partOf(w, wdoc, name),
    mark: (part, p, tag, op) => markFor(w, part, p, tag, op),
    effect: w.effect,
  });
  const plans = withPictures(w.constructs, given);
  const perOp = new Map<OpId, RevisionKey[]>();
  const fault = writeEach(w, wdoc, plans, perOp);
  if (fault !== null) return { ok: false, reason: fault };
  const constructs = writeConstructs(w.constructs, plans.filter(isConstruct));
  for (const [op, keys] of constructs.perOp) perOp.set(op, [...keys]);
  const formats = plans.filter((p): p is FormatPlan => p.k === "format");
  for (const p of formats) perOp.set(p.op, []);
  const formatted = writeFormats(
    {
      ctx,
      ids: w.ids,
      part: (part) => partOf(w, wdoc, part),
      formatted: w.effect.formatted,
      changed: w.effect.changed,
      perOp,
    },
    formats,
    wdoc.sheet,
  );
  if (!formatted.ok)
    return {
      ok: false,
      reason: { code: "core_fault", guard: "post_write_check", id: formatted.id },
    };
  for (const [name, byPara] of w.marks) {
    const part = w.parts.get(name);
    for (const [p, tags] of byPara) {
      const ordered = [...tags].sort((a, b) => (a.tag === b.tag ? 0 : a.tag === "ins" ? -1 : 1));
      const before = w.ids.keys.length;
      // First among splices at one offset, so a paragraph's new properties come before any content written there.
      if (part !== undefined) {
        const tagged = ordered.map((x) => x.tag);
        const all = withMark(part.n, p, tagged, w.ids, w.ctx.stamp, part.splices);
        part.splices.splice(0, part.splices.length, ...all);
      }
      w.ids.keys.slice(before).forEach((key, k) => {
        const op = ordered[k]?.op;
        if (op !== undefined) perOp.set(op, [...(perOp.get(op) ?? []), key]);
      });
    }
  }
  const defined = definitionEdits(
    state.doc,
    plans.flatMap((p) => [
      ...("defines" in p ? (p.defines ?? []) : []),
      ...("copies" in p && p.k !== "section" ? definesOf(p.copies) : []),
      ...(p.k === "insert" ? p.blocks.flatMap((b) => definesOf(b.copies)) : []),
    ]),
  );
  if (!defined.ok)
    return { ok: false, reason: { code: "core_fault", guard: "post_write_check", id: defined.id } };
  const edits: PartEdit[] = [...constructs.edits, ...defined.edits];
  try {
    for (const [part, { n, splices }] of w.parts) {
      const was = n.t.source;
      const now = spliceXml(was, splices);
      // A write that puts in no format change repeats none.
      const text = splices.some((s) => s.text.includes("rPrChange")) ? splitFormatsNumbered(was, now, () => w.ids.unrecorded()) : now;
      edits.push({ part, text });
    }
  } catch (error) {
    if (!(error instanceof RangeError)) throw error;
    return {
      ok: false,
      reason: { code: "core_fault", guard: "post_write_check", id: `splices ${error.message}` },
    };
  }
  const r = replaceParts(state.doc, edits);
  if (!r.ok)
    return {
      ok: false,
      reason: {
        code: "core_fault",
        guard: "post_write_check",
        id: `${r.refusal.reason}: ${r.refusal.detail}`,
      },
    };
  w.effect.revisions.push(...w.ids.keys);
  w.effect.parts.push(...edits.map((e) => e.part));
  return { ok: true, doc: r.doc, effect: w.effect, perOp, directDeleted: w.directDeleted };
}
