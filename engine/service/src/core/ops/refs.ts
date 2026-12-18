// Cross-references kept in step with the numbers. After a write, a REF field that shows a numbered paragraph's
// number, as it read before the write, shows its new one, written as a tracked replacement of its result (Word tracks
// a field update too). The fields whose result needs a layout or a rebuild, a table of contents and page numbers, are
// counted, not refreshed.
import type { DocState, OpEffect, ReceiptNote } from "@agentic-office/contracts";
import type { AnchorId, OpId, PartName, RevisionKey, TurnStamp } from "@agentic-office/types";
import { bindAnchors } from "../anchors/bind.ts";
import { replaceParts } from "../opc/index.ts";
import type { ViewBlock } from "../projection/model.ts";
import { viewOf } from "../projection/view.ts";
import { removes } from "../revisions/read/shape.ts";
import { deletedRun } from "../revisions/write/blocks.ts";
import { idFloor, RevisionIds } from "../revisions/write/index.ts";
import { closeRevision, newRun, openRevision, wAt } from "../revisions/write/xml.ts";
import { attr, child, fieldName, type Named, type Piece, type WPara } from "../wml/index.ts";
import { elementRange, spliceXml, TOKEN, type XmlSplice } from "../xml/index.ts";

type Field = Extract<Piece, { k: "field" }>;

/** The paragraph that holds element `i`, or the next paragraph when `i` is between two; -1 for none. */
function paraAt(n: Named, i: number): number {
  let p = n.t.parent[i] ?? -1;
  while (p >= 0 && n.name[p] !== "w:p") p = n.t.parent[p] ?? -1;
  for (let j = i + 1; p < 0 && j < n.t.count; j++) if (n.name[j] === "w:p") p = j;
  return p;
}

/** Each numbered body paragraph's computed label, by its element. */
function labelsByPara(blocks: readonly ViewBlock[]): Map<number, string> {
  const out = new Map<number, string>();
  for (const b of blocks) {
    const label = b.body.k === "text" ? (b.body.list?.label ?? "") : "";
    if (b.source.k === "p" && label !== "") out.set(b.source.para.at, label);
  }
  return out;
}

/** By bookmark name, the computed label of the body paragraph that holds its start, or the next one's. */
function labels(state: DocState): ReadonlyMap<string, string> {
  const view = viewOf(state.doc);
  const story = view.stories.find((s) => s.scope === "body");
  const n = view.wdoc.stories.find((s) => s.scope === "body")?.named;
  const out = new Map<string, string>();
  if (story === undefined || n === undefined) return out;
  const byPara = labelsByPara(story.blocks);
  for (let i = 0; i < n.t.count; i++) {
    if (n.name[i] !== "w:bookmarkStart") continue;
    const name = attr(n, i, "w", "name");
    const label = byPara.get(paraAt(n, i));
    if (name !== undefined && label !== undefined && !out.has(name)) out.set(name, label);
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

/** What a REF field to a paragraph's number becomes, or null when it shows anything else or is still right. */
function refreshed(
  f: Field,
  was: ReadonlyMap<string, string>,
  now: ReadonlyMap<string, string>,
): string | null {
  const words = f.instr.trim().split(/\s+/u);
  if (fieldName(f.instr) !== "REF" || !words.some((w) => /^\\[rnw]$/iu.test(w))) return null;
  const name = words[1] ?? "";
  const before = was.get(name);
  const after = now.get(name);
  if (before === undefined || after === undefined || before === after) return null;
  const result = shown(f.result).trim();
  const bare = (s: string): string => s.replace(/[.)]+$/u, "");
  if (result === before) return after;
  return result === bare(before) ? bare(after) : null;
}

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

export interface RefsDone {
  /** The paragraphs whose REF fields now show new numbers. */
  readonly paras: readonly WPara[];
  readonly splices: readonly XmlSplice[];
  readonly part: PartName | null;
  /** The fields a write cannot refresh: a table of contents, page numbers. */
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
  if (r.part === null || r.splices.length === 0) return { ...w, state: draft, notes };
  const source =
    viewOf(draft.doc).wdoc.stories.find((s) => s.part === r.part)?.named.t.source ?? "";
  const sorted = [...r.splices].sort((a, b) => a.from - b.from);
  const done = replaceParts(draft.doc, [{ part: r.part, text: spliceXml(source, sorted) }]);
  if (!done.ok) return null;
  const state: DocState = { doc: done.doc, anchors: draft.anchors };
  const bound = bindAnchors(viewOf(draft.doc), draft.anchors);
  const anchors = bound.stories.flatMap((s) =>
    s.story.blocks.flatMap((b, i) => {
      const a = s.anchors[i];
      return b.source.k === "p" && r.paras.includes(b.source.para) && a !== undefined ? [a] : [];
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
  const keys = ids.keys;
  const perOp = new Map(w.perOp);
  perOp.set(first, [...(perOp.get(first) ?? []), ...keys]);
  const effect: OpEffect = {
    ...w.effect,
    changed,
    revisions: [...w.effect.revisions, ...keys],
    parts: w.effect.parts.includes(r.part) ? w.effect.parts : [...w.effect.parts, r.part],
  };
  return { effect, perOp, state, notes };
}

/** The body's REF fields that show a number the write changed, each written as its new number. */
export function refreshRefs(
  base: DocState,
  draft: DocState,
  ids: RevisionIds,
  stamp: TurnStamp,
): RefsDone {
  const was = labels(base);
  const now = labels(draft);
  const view = viewOf(draft.doc);
  const story = view.wdoc.stories.find((s) => s.scope === "body");
  const changed = [...was].some(([name, label]) => now.get(name) !== label);
  if (story === undefined || !changed) return { paras: [], splices: [], part: null, left: [] };
  const n = story.named;
  const paras: WPara[] = [];
  const splices: XmlSplice[] = [];
  const left = new Set<string>();
  const visit = (p: WPara): void => {
    for (const f of fieldsIn(p.pieces)) {
      const kind = fieldName(f.instr);
      if (kind === "TOC" || kind === "PAGEREF")
        left.add(kind === "TOC" ? "the table of contents" : "page numbers");
      const text = refreshed(f, was, now);
      const runs = text === null ? [] : resultRuns(n, f);
      const last = runs.at(-1);
      if (text === null || last === undefined) continue;
      const w = wAt(n.t, last);
      const rPr = child(n, runs[0] ?? last, "w:rPr");
      const props =
        rPr < 0 ? "" : n.t.source.slice(elementRange(n.t, rPr).from, elementRange(n.t, rPr).to);
      const ins = `${openRevision(w, "ins", ids, stamp)}${newRun(w, props, text)}${closeRevision(w, "ins")}`;
      for (const r of runs)
        splices.push({
          ...elementRange(n.t, r),
          text: `${deletedRun(n, r, ids, stamp)}${r === last ? ins : ""}`,
        });
      if (!paras.includes(p)) paras.push(p);
    }
  };
  for (const b of view.stories.find((s) => s.scope === "body")?.blocks ?? [])
    if (b.source.k === "p") visit(b.source.para);
  return { paras, splices, part: story.part, left: [...left] };
}
