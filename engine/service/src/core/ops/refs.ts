// Cross-references kept in step with the numbers. After a write, a REF field that shows a numbered paragraph's number
// or a bookmark's words, as they read before the write, shows the new ones (ref-shown.ts), written as a tracked
// replacement of its result (Word tracks a field update too), in every story. The fields whose result needs a layout
// or a rebuild, a table of contents and page numbers, are counted, not refreshed.
import type { DocState, OpEffect, ReceiptNote } from "@agentic-office/contracts";
import {
  ownStamp,
  type AnchorId,
  type OpId,
  type PartName,
  type RevisionKey,
  type TurnStamp,
} from "@agentic-office/types";
import { bindAnchors } from "../anchors/bind.ts";
import { replaceParts } from "../opc/index.ts";
import type { ViewBlock } from "../projection/model.ts";
import { viewOf } from "../projection/view.ts";
import { removes } from "../revisions/read/shape.ts";
import { deletedRun } from "../revisions/write/blocks.ts";
import { idFloor, RevisionIds } from "../revisions/write/index.ts";
import { closeRevision, newRun, openRevision, reopenTags, wAt } from "../revisions/write/xml.ts";
import { revisionsOf } from "../revisions/registry/index.ts";
import {
  attr,
  child,
  fieldName,
  type Named,
  type Piece,
  type WBlock,
  type WPara,
} from "../wml/index.ts";
import { elementRange, spliceXml, tagName, TOKEN, type XmlSplice } from "../xml/index.ts";
import { textBetween } from "../contents/fields.ts";
import { paraAt } from "../contents/links.ts";
import { shownNow, type Target } from "./ref-shown.ts";

type Field = Extract<Piece, { k: "field" }>;

/** Where a paragraph that a pending move took away stands now, by its element: its half in its new place. */
export function movedTo(state: DocState): Map<number, number> {
  const out = new Map<number, number>();
  const body = viewOf(state.doc).wdoc.stories.find((s) => s.scope === "body");
  for (const e of revisionsOf(state.doc).entries) {
    if (e.kind !== "move" || e.part !== body?.part) continue;
    const side = (name: string): number[] =>
      [...new Set(e.elements.flatMap((f) => (f.name === name ? [f.para] : [])))].sort((x, y) => x - y);
    const to = side("w:moveTo");
    const from = side("w:moveFrom");
    if (from.length === to.length) from.forEach((p, k) => out.set(p, to[k] ?? p));
  }
  return out;
}

/** Each numbered body paragraph's number after those of the levels above it, by its element. */
function numbersByPara(state: DocState): Map<number, readonly string[]> {
  const view = viewOf(state.doc);
  const out = new Map<number, readonly string[]>();
  const lists = new Map<string, (string | undefined)[]>();
  for (const b of view.stories.find((s) => s.scope === "body")?.blocks ?? []) {
    const list = b.body.k === "text" ? b.body.list : null;
    if (list === null || b.source.k !== "p" || (list.label ?? "") === "") continue;
    const num = view.wdoc.numbering.nums.get(list.listId);
    const key = num?.abstract ?? `${list.listId}`;
    const above = (lists.get(key) ?? []).slice(0, list.level);
    above[list.level] = list.label ?? "";
    lists.set(key, above);
    out.set(
      b.source.para.at,
      [...above].filter((x) => x !== undefined),
    );
  }
  return out;
}

/** Whether a pending deletion takes paragraph `p`'s mark. */
const markDeleted = (n: Named, p: number): boolean =>
  child(n, child(n, child(n, p, "w:pPr"), "w:rPr"), "w:del") >= 0;

/**
 * By bookmark name, what the bookmark stands for: the body paragraph that holds its start, or the next one; none for
 * one struck with its words and its paragraph.
 */
function targets(state: DocState): ReadonlyMap<string, Target> {
  const n = viewOf(state.doc).wdoc.stories.find((s) => s.scope === "body")?.named;
  const out = new Map<string, Target>();
  if (n === undefined) return out;
  const numbers = numbersByPara(state);
  const moved = movedTo(state);
  const ends = new Map<string, number>();
  for (let i = 0; i < n.t.count; i++)
    if (n.name[i] === "w:bookmarkEnd") ends.set(attr(n, i, "w", "id") ?? "", i);
  for (let i = 0; i < n.t.count; i++) {
    if (n.name[i] !== "w:bookmarkStart") continue;
    const name = attr(n, i, "w", "name");
    if (name === undefined || out.has(name)) continue;
    const para = paraAt(n, i);
    const at = moved.get(para) ?? para;
    const end = ends.get(attr(n, i, "w", "id") ?? "") ?? -1;
    if (markDeleted(n, para) && end > i && textBetween(n, i, end) === "") continue;
    const whole = at === para && end > i && paraAt(n, end) === para;
    out.set(name, {
      numbers: numbers.get(at) ?? [],
      words: whole ? textBetween(n, i, end) : null,
      at,
      moved: at !== para,
    });
  }
  return out;
}

function* fieldsIn(pieces: readonly Piece[]): Generator<Field> {
  for (const p of pieces) {
    if (p.k === "field") yield p;
    else if (p.k === "link" || p.k === "control") yield* fieldsIn(p.children);
  }
}

const shown = (pieces: readonly Piece[]): string =>
  pieces
    .map((p) =>
      p.k === "text" && !removes(p.revs) ? p.text : p.k === "field" ? shown(p.result) : "",
    )
    .join("");

/** The runs of a field's result: those that hold text after its separator and before its end. */
function resultRuns(n: Named, f: Field): number[] {
  if (f.end < 0) return [];
  let sep = -1;
  for (let i = f.at; i < f.end && sep < 0; i++)
    if (n.name[i] === "w:fldChar" && attr(n, i, "w", "fldCharType") === "separate") sep = i;
  const out: number[] = [];
  for (let i = sep + 1; sep >= 0 && i < f.end; i++)
    if (n.name[i] === "w:r" && n.t.kind[i] === TOKEN.start && child(n, i, "w:t") >= 0) out.push(i);
  return out;
}

interface RefsDone {
  /** What the view blocks whose REF fields now show new numbers were read from. */
  readonly sources: ReadonlySet<ViewBlock["source"]>;
  readonly splices: ReadonlyMap<PartName, readonly XmlSplice[]>;
  /** The fields a write cannot refresh: a table of contents, page numbers, a reference in a form not known. */
  readonly left: readonly string[];
}

/** Each text block's text by its anchor. */
function textsOf(state: DocState): Map<AnchorId, string> {
  const out = new Map<AnchorId, string>();
  for (const s of bindAnchors(viewOf(state.doc), state.anchors).stories)
    s.story.blocks.forEach((b, i) => {
      const a = s.anchors[i];
      if (a !== undefined && b.body.k === "text") out.set(a, b.body.text);
    });
  return out;
}

interface Written {
  readonly effect: OpEffect;
  readonly perOp: ReadonlyMap<OpId, readonly RevisionKey[]>;
}

/**
 * A written draft with its cross-references refreshed: the refreshed blocks declared changed by the batch's first
 * operation, their revisions its own, and a note of the fields left as they were. Null when the part no longer reads.
 */
export function withRefs(
  base: DocState,
  draft: DocState,
  w: Written,
  first: OpId,
  stamp: TurnStamp,
  floor?: number,
): (Written & { readonly state: DocState; readonly notes: ReceiptNote[] }) | null {
  const ids = new RevisionIds(idFloor(draft.doc, floor));
  const r = refreshRefs(base, draft, ids, stamp);
  const notes: ReceiptNote[] = r.left.length === 0 ? [] : [{ note: "fields_left", fields: r.left }];
  if (r.splices.size === 0) return { ...w, state: draft, notes };
  const source = (part: PartName): string =>
    viewOf(draft.doc).wdoc.stories.find((s) => s.part === part)?.named.t.source ?? "";
  const done = replaceParts(
    draft.doc,
    [...r.splices].map(([part, splices]) => ({
      part,
      text: spliceXml(source(part), [...splices].sort((a, b) => a.from - b.from)),
    })),
  );
  if (!done.ok) return null;
  const state: DocState = { doc: done.doc, anchors: draft.anchors };
  const bound = bindAnchors(viewOf(draft.doc), draft.anchors);
  const anchors = bound.stories.flatMap((s) =>
    s.story.blocks.flatMap((b, i) => {
      const a = s.anchors[i];
      return r.sources.has(b.source) && a !== undefined ? [a] : [];
    }),
  );
  const was = textsOf(base);
  const now = textsOf(state);
  const changed = w.effect.changed.map((c) =>
    anchors.includes(c.anchor) ? { ...c, after: now.get(c.anchor) ?? c.after } : c,
  );
  for (const anchor of anchors)
    if (
      !changed.some((c) => c.anchor === anchor) &&
      !w.effect.inserted.some((c) => c.anchor === anchor)
    )
      changed.push({
        op: first,
        anchor,
        before: was.get(anchor) ?? "",
        after: now.get(anchor) ?? "",
      });
  const inserted = w.effect.inserted.map((x) =>
    anchors.includes(x.anchor) ? { ...x, text: now.get(x.anchor) ?? x.text } : x,
  );
  const keys = ids.keys;
  const perOp = new Map(w.perOp);
  perOp.set(first, [...(perOp.get(first) ?? []), ...keys]);
  const effect: OpEffect = {
    ...w.effect,
    changed,
    inserted,
    revisions: [...w.effect.revisions, ...keys],
    parts: [...new Set([...w.effect.parts, ...r.splices.keys()])],
  };
  return { effect, perOp, state, notes };
}

/** The paragraphs of a view block: its own, or those of the control it stands for. */
function parasIn(source: ViewBlock["source"]): readonly WPara[] {
  if (source.k === "p") return [source.para];
  const inside = (blocks: readonly WBlock[]): WPara[] =>
    blocks.flatMap((b) => (b.k === "p" ? [b] : b.k === "sdt" ? inside(b.blocks) : []));
  return source.k === "sdt" ? inside(source.sdt.blocks) : [];
}

/** The elements around run `r` up to the pending addition it stands in, innermost first; none in no addition. */
function addition(n: Named, r: number): number[] {
  const chain: number[] = [];
  for (let a = n.t.parent[r] ?? -1; a >= 0 && n.name[a] !== "w:p"; a = n.t.parent[a] ?? -1) {
    chain.push(a);
    if (n.name[a] === "w:ins" || n.name[a] === "w:moveTo") return chain;
  }
  return [];
}

/**
 * A field's result taken out and `text` put in, in the look of the result's first run. In an insertion of the turn's
 * own the text takes the result's place; in another addition it goes between the halves of it, since none holds one.
 */
function resultSplices(
  n: Named,
  f: Field,
  text: string,
  ids: RevisionIds,
  stamp: TurnStamp,
): XmlSplice[] {
  const runs = resultRuns(n, f);
  const last = runs.at(-1);
  if (last === undefined) return [];
  const w = wAt(n.t, last);
  const rPr = child(n, runs[0] ?? last, "w:rPr");
  const range = rPr < 0 ? null : elementRange(n.t, rPr);
  const props = range === null ? "" : n.t.source.slice(range.from, range.to);
  const around = addition(n, last);
  const outer = around.at(-1) ?? -1;
  const by = (name: string): string | undefined => attr(n, outer, "w", name);
  if (n.name[outer] === "w:ins" && ownStamp(stamp, by("author"), by("date")))
    return runs.map((r) => ({
      ...elementRange(n.t, r),
      text: r === last ? newRun(w, props, text) : "",
    }));
  const shut = around.map((a) => `</${tagName(n.t, a)}>`).join("");
  const ins = `${openRevision(w, "ins", ids, stamp)}${newRun(w, props, text)}${closeRevision(w, "ins")}`;
  const put = `${shut}${ins}${reopenTags(n.t, around, () => ids.unrecorded())}`;
  return runs.map((r) => ({
    ...elementRange(n.t, r),
    text: `${deletedRun(n, r, ids, stamp)}${r === last ? put : ""}`,
  }));
}

/** The REF fields of every story that show what the write changed, each written as Word would show it now. */
function refreshRefs(
  base: DocState,
  draft: DocState,
  ids: RevisionIds,
  stamp: TurnStamp,
): RefsDone {
  const was = targets(base);
  const now = targets(draft);
  const own = (t: Target | undefined): string | undefined => t?.numbers.at(-1);
  const renumbered = [...was].some(
    ([name, t]) => own(t) !== undefined && own(now.get(name)) !== own(t),
  );
  const view = viewOf(draft.doc);
  const movedHere = new Set(movedTo(draft).values());
  const sources = new Set<ViewBlock["source"]>();
  const splices = new Map<PartName, XmlSplice[]>();
  const left = new Set<string>();
  view.stories.forEach((story, k) => {
    const n = view.wdoc.stories[k]?.named;
    if (n === undefined) return;
    for (const { source } of story.blocks)
      for (const p of parasIn(source))
        for (const f of fieldsIn(p.pieces)) {
          const kind = fieldName(f.instr);
          const body = story.scope === "body" && source.k === "p";
          if (renumbered && body && (kind === "TOC" || kind === "PAGEREF"))
            left.add(kind === "TOC" ? "the table of contents" : "page numbers");
          const name = f.instr.trim().split(/\s+/u)[1] ?? "";
          const [a, b] = [was.get(name), now.get(name)];
          if (kind !== "REF" || a === undefined || b === undefined) continue;
          const place = { at: p.at, moved: movedHere.has(p.at) };
          const next = shownNow(f.instr, shown(f.result), a, b, place);
          if (next === "left") left.add(`the reference "${shown(f.result).trim()}"`);
          if (next === null || next === "left") continue;
          const made = resultSplices(n, f, next.text, ids, stamp);
          if (made.length === 0) continue;
          splices.set(story.part, [...(splices.get(story.part) ?? []), ...made]);
          sources.add(source);
        }
  });
  return { sources, splices, left: [...left] };
}
