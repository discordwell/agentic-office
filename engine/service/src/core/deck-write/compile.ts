// A planned batch turned into the package: each slide's holders answer for the pieces it deletes and the bodies whose
// paragraphs move, every body is written back over its paragraphs, deleted pieces are cut, new pieces go in front, new
// notes slides are added, and every relationship no markup of its part names any more is dropped, so a link or picture
// inside a deleted piece goes with it when nothing else uses it.
import type { RefusalReason } from "@agentic-office/contracts";
import type { PartName, SlideKey } from "@agentic-office/types";
import { DECK_HOLDERS } from "../deck-refs/holders-list.ts";
import {
  combineEdits,
  holdersFor,
  type BodyChange,
  type DeckChangeKind,
  type DeletedPiece,
  type SlideChange,
  type TokenEdit,
} from "../deck-refs/holders.ts";
import { prefixFor } from "../deck-refs/run-rels.ts";
import { emptiedNodes } from "../deck-refs/timing.ts";
import { relationshipsOf } from "../opc/index.ts";
import { pieceAt, type PieceModel, type SlideModel } from "../pml/index.ts";
import { MC, P, R, kid } from "../pml/xml.ts";
import { elementRange, localName, tagName, namespaceOf } from "../xml/access.ts";
import { spliceXml, type XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { writeNotes } from "./notes.ts";
import type { Built } from "./parts.ts";
import type { DeckWork } from "./work.ts";

export type Compiled =
  | {
      readonly ok: true;
      readonly built: Extract<Built, { ok: true }>;
      readonly removedWith: readonly string[];
      readonly said: readonly string[];
    }
  | { readonly ok: false; readonly reason: RefusalReason };

const fault = (id: string): RefusalReason => ({
  code: "core_fault",
  guard: "post_write_check",
  id,
});

/** A group whose every member the batch deletes goes too, as PowerPoint deletes an emptied group. */
function wholeGroups(w: DeckWork, slide: SlideModel, list: DeletedPiece[]): DeletedPiece[] {
  let out = list;
  for (let changed = true; changed;) {
    changed = false;
    const gone = new Set(out.flatMap((d) => d.ids));
    for (const d of out) {
      const n = w.bound.nodeOf(d.anchor);
      if (n === null || n.path.length < 2) continue;
      const up = n.path.slice(0, -1);
      const group = pieceAt(slide.pieces, up);
      const anchor = w.bound.anchorOf(slide.key, up.length > 1 ? "member" : "piece", up);
      if (group === null || anchor === null || !group.children.every((c) => gone.has(c.fileId)))
        continue;
      const ids = (p: PieceModel): number[] => [p.fileId, ...p.children.flatMap(ids)];
      out = [
        ...out.filter((x) => !ids(group).includes(x.piece.fileId)),
        { anchor, piece: group, ids: ids(group) },
      ];
      w.anchors.removed.push({ op: w.opId(0), anchor });
      changed = true;
      break;
    }
  }
  return out;
}

/** The element a deleted piece is cut as: the piece, or the mc:AlternateContent that holds it. */
function cutOf(t: XmlTokens, piece: PieceModel): { from: number; to: number } {
  let el = piece.src.token;
  if (piece.alternate)
    for (let p = t.parent[el] ?? -1; p !== -1; p = t.parent[p] ?? -1)
      if (localName(tagName(t, p)) === "AlternateContent" && namespaceOf(t, p) === MC) {
        el = p;
        break;
      }
  return elementRange(t, el);
}

function bodyChanges(w: DeckWork, slide: SlideModel): BodyChange[] {
  return [...w.bodies.values()].flatMap((b) => {
    if (
      b.loc.slide.key !== slide.key ||
      b.loc.cell !== null ||
      b.loc.piece === null ||
      b.loc.part !== slide.part ||
      !b.changed()
    )
      return [];
    return [{ spid: b.loc.piece.fileId, anchor: b.loc.holder, fates: b.fates(), added: b.added() }];
  });
}

function holderEdits(
  w: DeckWork,
  change: SlideChange,
):
  | { ok: true; edits: TokenEdit[]; removed: string[]; said: string[] }
  | { ok: false; reason: RefusalReason } {
  const kinds: DeckChangeKind[] = [];
  if (change.deleted.length > 0) kinds.push("piece_deleted");
  if (change.bodies.length > 0) kinds.push("paragraphs");
  if (kinds.length === 0) return { ok: true, edits: [], removed: [], said: [] };
  const found = holdersFor(kinds, DECK_HOLDERS);
  if (!found.ok) return { ok: false, reason: fault(`no holder of ${found.missing.join(", ")}`) };
  const ids = new Map<number, ReturnType<typeof w.bound.anchorOf>>();
  const walk = (pieces: readonly PieceModel[], path: readonly number[]): void =>
    pieces.forEach((p, i) => {
      const at = [...path, i];
      ids.set(p.fileId, w.bound.anchorOf(change.slide.key, at.length > 1 ? "member" : "piece", at));
      walk(p.children, at);
    });
  walk(change.slide.pieces, []);
  const removedEls = new Set<number>();
  const ctx = {
    doc: w.state.doc,
    bound: w.bound,
    removed: removedEls,
    anchorOfId: (id: number) => ids.get(id) ?? null,
  };
  const edits: TokenEdit[] = [];
  const removed: string[] = [];
  const said: string[] = [];
  for (const h of found.holders) {
    const r = h.rewrite(ctx, change);
    if (!r.ok) return r;
    edits.push(...r.edits);
    removed.push(...r.removed);
    said.push(...r.said);
  }
  const timing = change.slide.timing;
  if (timing !== null && removedEls.size > 0) emptiedNodes(change.t, timing.src.token, removedEls);
  return {
    ok: true,
    edits: [...edits, ...[...removedEls].map((e) => ({ remove: e }))],
    removed,
    said,
  };
}

/** Where new pieces go: in front of every piece, before the shape tree's p:extLst. */
export function frontOf(t: XmlTokens): number {
  const cSld = kid(t, t.root, "cSld", P);
  const tree = cSld === undefined ? undefined : kid(t, cSld, "spTree", P);
  if (tree === undefined) return t.source.length;
  const ext = kid(t, tree, "extLst", P);
  return ext !== undefined ? (t.start[ext] ?? 0) : (t.start[t.pair[tree] ?? tree] ?? 0);
}

/** Relationship ids the part's markup names, under the prefix it binds to the relationships namespace. */
function namedIds(text: string, rPfx: string | null): Set<string> {
  if (rPfx === null) return new Set();
  const re = new RegExp(
    `\\s${rPfx.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&")}:[A-Za-z]+="([^"]*)"`,
    "gu",
  );
  return new Set([...text.matchAll(re)].map((m) => m[1] ?? ""));
}

function dropUnnamed(w: DeckWork, part: PartName, splices: readonly XmlSplice[]): void {
  const t = w.plan.tokens(part);
  const rPfx = prefixFor(t, R);
  const before = namedIds(t.source, rPfx);
  const after = namedIds(spliceXml(t.source, splices), rPfx);
  for (const r of relationshipsOf(w.state.doc, part))
    if (before.has(r.id) && !after.has(r.id)) w.plan.unrelate(part, r.id);
}

export function compile(w: DeckWork): Compiled {
  try {
    return compiled(w);
  } catch (e) {
    if (e instanceof RangeError) return { ok: false, reason: fault(`splice: ${e.message}`) };
    throw e;
  }
}

function compiled(w: DeckWork): Compiled {
  const splices = new Map<PartName, XmlSplice[]>();
  const add = (part: PartName, s: XmlSplice | readonly XmlSplice[]): void => {
    splices.set(part, [...(splices.get(part) ?? []), ...(Array.isArray(s) ? s : [s as XmlSplice])]);
  };
  const removedWith: string[] = [];
  const said: string[] = [];
  const slides = new Set<SlideKey>([
    ...w.deleted.keys(),
    ...[...w.bodies.values()].map((b) => b.loc.slide.key),
  ]);
  for (const t of w.tables) add(t.slide.part, { from: t.from, to: t.to, text: t.xml });
  for (const slide of w.state.deck.slides) {
    if (!slides.has(slide.key)) continue;
    const t = w.plan.tokens(slide.part);
    const deleted = wholeGroups(w, slide, w.deleted.get(slide.key) ?? []);
    if (deleted.length > 0) w.deleted.set(slide.key, deleted);
    const change: SlideChange = { op: w.opId(0), slide, t, deleted, bodies: bodyChanges(w, slide) };
    const h = holderEdits(w, change);
    if (!h.ok) return h;
    removedWith.push(...h.removed);
    said.push(...h.said);
    add(slide.part, combineEdits(t, h.edits));
    for (const d of deleted) add(slide.part, { ...cutOf(t, d.piece), text: "" });
  }
  for (const b of w.bodies.values()) {
    const s = b.splice();
    if (s !== null) add(b.loc.part, s);
  }
  for (const p of w.pieces) {
    const at = frontOf(w.plan.tokens(p.slide.part));
    add(p.slide.part, { from: at, to: at, text: p.xml });
  }
  for (const [part, list] of splices) {
    for (const s of list) w.plan.splice(part, s);
    dropUnnamed(w, part, list);
  }
  const taken = new Set<string>();
  for (const n of w.notes.values()) writeNotes(w, n, taken);
  const built = w.plan.build();
  if (!built.ok)
    return { ok: false, reason: fault(`package: ${built.refusal.reason} ${built.refusal.detail}`) };
  return { ok: true, built, removedWith, said };
}
