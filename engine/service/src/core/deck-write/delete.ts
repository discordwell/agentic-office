// delete_units: paragraphs with their sub-bullets or alone, bullet groups, or whole pieces. A piece goes with its members, its
// effects and builds, and the relationships nothing else names; the holders refuse it when an animation, a connector,
// a comment or an unknown extension still names it. A cell is table structure, a slide is deck.slides', and the notes
// unit empties the slide's notes.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, DeleteUnits, OpId } from "@agentic-office/types";
import type { BulletItem } from "@agentic-office/contracts";
import { bulletGroups } from "../pieces/groups.ts";
import { plainText } from "../pieces/text.ts";
import type { PieceModel } from "../pml/index.ts";
import { claimBody, claimDelete } from "./claims.ts";
import {
  holdsRun,
  joined,
  labelMatch,
  mismatch,
  pieceExpectOk,
  pieceLabels,
  stops,
} from "./expect.ts";
import { isBlock } from "../pieces/under-table.ts";
import { followsGone } from "./table/follow.ts";
import { wrongUnit } from "./target.ts";
import { paragraphAnchor, textAt, unitAt, type BodyLoc, type Unit } from "./units.ts";
import { paraKey, type DeckWork } from "./work.ts";

/** The paragraph's item in its body's bullet groups with every sub-point under it, or the paragraph alone. */
export function withSubpoints(w: DeckWork, loc: BodyLoc, p: number): number[] {
  if (loc.cell !== null || loc.path[0] === -1) return [p];
  const find = (items: readonly BulletItem[]): BulletItem | null => {
    for (const i of items) {
      if (i.paragraph === p) return i;
      const hit = find(i.children);
      if (hit !== null) return hit;
    }
    return null;
  };
  const all = (i: BulletItem): number[] => [i.paragraph, ...i.children.flatMap(all)];
  for (const g of bulletGroups(w.state.deck, loc.slide, loc.path)) {
    const item = find(g.items);
    if (item !== null) return all(item);
  }
  return [p];
}

function ids(p: PieceModel): number[] {
  return [p.fileId, ...p.children.flatMap(ids)];
}

/** Paragraphs of a body deleted by op `index`, each claimed by it. */
export function deleteParagraphs(
  w: DeckWork,
  loc: BodyLoc,
  ps: readonly number[],
  index: number,
  id: OpId,
  anchor: AnchorId,
): RefusalReason | null {
  const clash = claimBody(w, loc, index, anchor);
  if (clash !== null) return clash;
  const body = w.body(loc);
  for (const p of ps) {
    const c = w.claim(paraKey(loc, p), index, anchor);
    if (c !== null) return c;
    const s = body.at(p);
    s.gone = "deleted";
    s.by = id;
    const own = paragraphAnchor(w.bound, loc, p);
    if (own !== loc.holder) w.anchors.removed.push({ op: id, anchor: own });
  }
  return null;
}

/** The piece deleted by op `index`; `covered`: an empty placeholder a new piece's box covers (claimDelete). */
export function deletePiece(
  w: DeckWork,
  u: Extract<Unit, { kind: "piece" | "member" }>,
  index: number,
  id: OpId,
  covered = false,
): RefusalReason | null {
  const clash = claimDelete(w, u.slide, u.path, index, u.anchor, covered);
  if (clash !== null) return clash;
  const list = w.deleted.get(u.slide.key) ?? [];
  if (list.some((d) => d.anchor === u.anchor)) return null;
  list.push({ anchor: u.anchor, piece: u.piece, ids: ids(u.piece) });
  w.deleted.set(u.slide.key, list);
  w.anchors.removed.push({ op: id, anchor: u.anchor });
  if (isBlock(u.piece)) followsGone(w, id, u.slide, u.piece);
  return null;
}

function groupFirstWords(loc: BodyLoc, first: number): string {
  const para = loc.body.paragraphs[first];
  return para === undefined ? "" : plainText(para);
}

function planOne(
  w: DeckWork,
  t: DeleteUnits["targets"][number],
  index: number,
  id: OpId,
): RefusalReason | null {
  const r = unitAt(w.bound, t.anchor);
  if (!r.ok) return r.reason;
  const u = r.value;
  switch (u.kind) {
    case "paragraph": {
      const text = textAt(u.body, u.paragraph);
      if (!holdsRun(text, t.expect)) return mismatch(w.bound, u.anchor, t.expect, text);
      return deleteParagraphs(
        w,
        u.body,
        t.alone === true ? [u.paragraph] : withSubpoints(w, u.body, u.paragraph),
        index,
        id,
        u.anchor,
      );
    }
    case "bullet_group": {
      const text = groupFirstWords(u.body, u.first);
      const n = u.last - u.first + 1;
      if (!holdsRun(text, t.expect) && !labelMatch(`${n} bullets`, t.expect))
        return mismatch(w.bound, u.anchor, t.expect, text);
      const ps = Array.from({ length: n }, (_, k) => u.first + k);
      w.anchors.removed.push({ op: id, anchor: u.anchor });
      return deleteParagraphs(w, u.body, ps, index, id, u.anchor);
    }
    case "piece":
    case "member":
      if (!pieceExpectOk(w.bound, u, t.expect))
        return mismatch(w.bound, u.anchor, t.expect, pieceLabels(w.bound, u)[0] ?? "");
      return deletePiece(w, u, index, id);
    case "notes": {
      if (u.body === null) return { code: "no_change", index, why: "already_empty" };
      const all = u.body.body.paragraphs.map((_, k) => k);
      return deleteParagraphs(w, u.body, all, index, id, u.anchor);
    }
    case "cell":
      return wrongUnit(
        u,
        "a bullet, a paragraph, a box or a piece; a table's row or column",
        "deck.table",
      );
    case "slide":
      return wrongUnit(u, "a bullet, a paragraph, a box or a piece", "deck.slides");
  }
}

export function planDelete(
  w: DeckWork,
  op: DeleteUnits,
  index: number,
  id: OpId,
): RefusalReason | null {
  if (op.targets.length === 0)
    return {
      code: "invalid_input",
      issues: [
        {
          path: `ops[${index}].targets`,
          problem: "empty",
          expected: "one target or more",
          didYouMean: null,
        },
      ],
    };
  let refused: RefusalReason | null = null;
  for (const t of op.targets) {
    refused = joined(refused, planOne(w, t, index, id));
    if (stops(refused)) return refused;
  }
  return refused;
}
