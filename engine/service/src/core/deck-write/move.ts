// move_bullets: bullets moved before or after a bullet, or to the end of another box, on this slide or another. They
// keep their words, order, levels and anchors and take their sub-bullets unless they go alone. Moved to another box they
// drop the explicit look their old class gave them, but for the bullet they draw, and take that of the line beside them
// in a free box, or else the habits of the class they join; moved to another slide, each relationship they name is
// re-created there. A box anchor means all its bullets. A move lands where its target stood in the draft before the
// batch, and an empty placeholder it fills gives up its empty line.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, BulletsOp, OpId } from "@agentic-office/types";
import { carryRelationships } from "../deck-refs/run-rels.ts";
import { effectivePara, type PieceModel } from "../pml/index.ts";
import { plainText } from "../pieces/text.ts";
import { lineBeside, takeBeside } from "./beside-look.ts";
import { classFor, classOfParagraph, dropClassValues, habits, takeHabits } from "./class-look.ts";
import { claimBody } from "./claims.ts";
import type { Slot } from "./body.ts";
import { bulletOn } from "./bullet-off.ts";
import { withSubpoints } from "./delete.ts";
import { fillEmpty } from "./insert.ts";
import { holdsRun, joined, mismatch, pieceExpectOk, pieceLabels, stops } from "./expect.ts";
import { isTitle, takesLevels } from "./levels.ts";
import { levelOf, onRuns, writePara } from "./para.ts";
import { wrongUnit } from "./target.ts";
import {
  no,
  ok,
  paragraphAnchor,
  unitAt,
  type BodyLoc,
  type Resolved,
  type Unit,
} from "./units.ts";
import { paraKey, type DeckWork } from "./work.ts";

type Move = Extract<BulletsOp, { op: "move_bullets" }>;
interface Source {
  readonly loc: BodyLoc;
  readonly ps: readonly number[];
  readonly unit: Unit;
  /** A bullet group's anchor, retired as its bullets join another body's units. */
  readonly group: AnchorId | null;
}
interface Dest {
  readonly loc: BodyLoc;
  readonly where: { readonly before: number } | { readonly after: number } | "end";
  readonly unit: Unit;
}

const textOf = (loc: BodyLoc, p: number): string => {
  const para = loc.body.paragraphs[p];
  return para === undefined ? "" : plainText(para);
};

/** The paragraph of its body a move lands beside. */
const paragraphAt = ({ loc, where }: Dest): number =>
  where === "end" ? loc.body.paragraphs.length - 1 : "before" in where ? where.before : where.after;

/** Before or after a bullet, or a bullet group's first or last. */
function beside(u: Unit, where: "before" | "after"): Resolved<Dest> {
  if (u.kind === "paragraph")
    return ok({
      loc: u.body,
      where: where === "before" ? { before: u.paragraph } : { after: u.paragraph },
      unit: u,
    });
  if (u.kind === "bullet_group")
    return ok({
      loc: u.body,
      where: where === "before" ? { before: u.first } : { after: u.last },
      unit: u,
    });
  return no(wrongUnit(u, `a bullet to move ${where}`, null));
}

const isContent = (p: PieceModel): boolean =>
  p.placeholder !== null && (p.placeholder.type === "body" || p.placeholder.type === "obj");

/** A slide named as the place to move into: its one content placeholder (slide_to_content). */
function contentOf(w: DeckWork, u: Extract<Unit, { kind: "slide" }>): AnchorId | null {
  const content = u.slide.pieces.flatMap((p, i) => (isContent(p) ? [i] : []));
  const only = content.length === 1 ? content[0] : undefined;
  return only === undefined ? null : w.bound.anchorOf(u.slide.key, "piece", [only]);
}

function destOf(w: DeckWork, op: Move, index: number): Resolved<Dest> {
  const r = unitAt(w.bound, op.to);
  if (!r.ok) return r;
  const u = r.value;
  if (op.where !== "into") return beside(u, op.where);
  if (u.kind === "slide") {
    const a = contentOf(w, u);
    if (a === null)
      return no(wrongUnit(u, "a box, notes, or a slide with one content placeholder", null));
    w.facts.notes.push({
      note: "deck_repaired",
      rule: "slide_to_content",
      field: `ops[${index}].to`,
      from: u.anchor,
      to: a,
      anchor: u.anchor,
    });
    return destOf(w, { ...op, to: a }, index);
  }
  const loc =
    u.kind === "piece" || u.kind === "member" || u.kind === "cell" || u.kind === "notes"
      ? u.body
      : null;
  if (loc === null) return no(wrongUnit(u, "a box, a cell or notes that hold text", null));
  // A moved bullet would carry its own look into the title; words written in take the title's.
  if (!takesLevels(loc) && loc.piece?.placeholder != null)
    return no(
      wrongUnit(
        u,
        "a box that holds bullets, not a title: write the words into the title and delete the paragraph",
        "doc.insert",
      ),
    );
  return ok({ loc, where: "end", unit: u });
}

function sourceOf(w: DeckWork, item: Move["items"][number], alone: boolean): Resolved<Source> {
  const r = unitAt(w.bound, item.anchor);
  if (!r.ok) return r;
  const u = r.value;
  // A box's last paragraph moves out of it as any other does, a title's too, which then stands empty.
  if (u.kind === "paragraph" || u.kind === "bullet_group") {
    const first = u.kind === "paragraph" ? u.paragraph : u.first;
    if (!holdsRun(textOf(u.body, first), item.expect))
      return no(mismatch(w.bound, u.anchor, item.expect, textOf(u.body, first)));
    const ps =
      u.kind === "paragraph"
        ? alone
          ? [u.paragraph]
          : withSubpoints(w, u.body, u.paragraph)
        : Array.from({ length: u.last - u.first + 1 }, (_, k) => u.first + k);
    return ok({ loc: u.body, ps, unit: u, group: u.kind === "bullet_group" ? u.anchor : null });
  }
  if ((u.kind === "piece" || u.kind === "member") && u.body !== null) {
    if (!takesLevels(u.body))
      return no(wrongUnit(u, "a box of bullets, not a title or a one-paragraph text box", null));
    if (!pieceExpectOk(w.bound, u, item.expect))
      return no(mismatch(w.bound, u.anchor, item.expect, pieceLabels(w.bound, u)[0] ?? ""));
    const ps = u.body.body.paragraphs.flatMap((para, k) =>
      plainText(para).trim() === "" ? [] : [k],
    );
    return ok({ loc: u.body, ps, unit: u, group: null });
  }
  return no(
    wrongUnit(
      u,
      "bullets, a bullet group or a box of bullets",
      u.kind === "slide" ? "deck.slides" : null,
    ),
  );
}

/** The character a paragraph has for its bullet, its own or its level's; null for one that draws none, or a number. */
function dotOf(w: DeckWork, loc: BodyLoc, p: number): string | null {
  const b = effectivePara(w.state.deck, loc.slide, loc.at, p).bullet;
  return b.kind === "char" ? b.char : null;
}

/**
 * A moved paragraph as it lands: across bodies it states its look on its runs, drops its old class's values and takes
 * the look of the line beside it in a free box, or else the new class's habits, and its relationships are carried across slides.
 */
function landed(w: DeckWork, src: Source, p: number, dest: Dest, id: OpId): Slot {
  const from = w.body(src.loc).at(p);
  let para = from.para;
  const across = src.loc.key !== dest.loc.key;
  if (across && w.ctx.classes) {
    const old = classOfParagraph(w, src.loc, p);
    para = onRuns(para);
    if (old !== null) para = dropClassValues(para, old.look);
    const near = lineBeside(w, dest.loc, paragraphAt(dest));
    para = near === null ? takeHabits(para, habits(classFor(w, dest.loc, levelOf(para)))) : takeBeside(para, near);
    // A line that drew a bullet draws one among lines that have none too, but in a title or the notes.
    const dot = isTitle(dest.loc) || "notes" in dest.loc.at ? null : dotOf(w, src.loc, p);
    if (dot !== null) para = { ...para, pPr: bulletOn(w.state.deck, dest.loc, levelOf(para), para, dot) };
  }
  const xml = para === from.para && from.raw !== null ? from.raw : writePara(para);
  const carried = carryRelationships(
    w.state.doc,
    w.plan,
    xml,
    { part: src.loc.part, t: w.plan.tokens(src.loc.part) },
    { part: dest.loc.part, t: w.plan.tokens(dest.loc.part) },
  );
  const own = paragraphAnchor(w.bound, src.loc, p);
  const anchor = own === src.loc.holder ? null : own;
  return {
    origin: null,
    para,
    raw: carried,
    gone: null,
    by: id,
    made: anchor === null ? w.mint(id) : null,
    moved: { anchor, from: src.loc, origin: p },
  };
}

function overlaps(
  sources: readonly Source[],
  dest: Dest,
  index: number,
  anchor: AnchorId,
): RefusalReason | null {
  for (const s of sources) {
    if (
      s.unit.anchor === dest.unit.anchor ||
      (s.loc.key === dest.loc.key &&
        dest.where !== "end" &&
        s.ps.includes("before" in dest.where ? dest.where.before : dest.where.after))
    )
      return { code: "batch_overlap", first: index, second: index, anchor };
    if ((s.unit.kind === "piece" || s.unit.kind === "member") && s.loc.key === dest.loc.key)
      return { code: "batch_overlap", first: index, second: index, anchor };
  }
  return null;
}

/** One moved paragraph taken from its body: the slot that lands, declared with the anchor it keeps or is given. */
function take(w: DeckWork, s: Source, p: number, d: Dest, id: OpId): Slot {
  const from = w.body(s.loc).at(p);
  from.by = id;
  let anchor: AnchorId | null = paragraphAnchor(w.bound, s.loc, p);
  let slot = from;
  if (s.loc.key !== d.loc.key) {
    slot = landed(w, s, p, d, id);
    from.gone = "moved";
    anchor = slot.moved?.anchor ?? slot.made;
  }
  const level = s.loc.body.paragraphs[p]?.level;
  if (anchor !== null)
    w.declare({
      op: id,
      anchor,
      kind: "paragraph",
      text: textOf(s.loc, p),
      box: null,
      ...(level === undefined ? {} : { level }),
    });
  return slot;
}

/** Every paragraph the sources name, in the draft's order, each once. */
function takeAll(
  w: DeckWork,
  sources: readonly Source[],
  d: Dest,
  index: number,
  id: OpId,
): Slot[] | RefusalReason {
  const order = (s: Source): number => s.loc.index * 1e6 + (s.loc.path[0] ?? 0) * 1e3;
  const moved: Slot[] = [];
  const seen = new Set<string>();
  for (const s of [...sources].sort((a, b) => order(a) - order(b))) {
    const c = claimBody(w, s.loc, index, s.unit.anchor);
    if (c !== null) return c;
    if (s.group !== null) w.anchors.removed.push({ op: id, anchor: s.group });
    for (const p of [...s.ps].sort((a, b) => a - b)) {
      const key = paraKey(s.loc, p);
      if (seen.has(key)) continue;
      seen.add(key);
      const taken = w.claim(key, index, s.unit.anchor);
      if (taken !== null) return taken;
      moved.push(take(w, s, p, d, id));
    }
  }
  return moved;
}

const noItems = (index: number): RefusalReason => ({
  code: "invalid_input",
  issues: [
    {
      path: `ops[${index}].items`,
      problem: "empty",
      expected: "one bullet or more",
      didYouMean: null,
    },
  ],
});

export function planMove(w: DeckWork, op: Move, index: number, id: OpId): RefusalReason | null {
  if (op.items.length === 0) return noItems(index);
  const dest = destOf(w, op, index);
  if (!dest.ok) return dest.reason;
  const sources: Source[] = [];
  let refused: RefusalReason | null = null;
  for (const item of op.items) {
    const s = sourceOf(w, item, op.alone === true);
    refused = joined(refused, s.ok ? null : s.reason);
    if (stops(refused)) return refused;
    if (s.ok) sources.push(s.value);
  }
  if (refused !== null) return refused;
  const d = dest.value;
  const clash =
    overlaps(sources, d, index, op.to) ??
    w.claim(`dest:${d.loc.key}:${JSON.stringify(d.where)}`, index, op.to) ??
    claimBody(w, d.loc, index, op.to);
  if (clash !== null) return clash;
  const moved = takeAll(w, sources, d, index, id);
  if (!Array.isArray(moved)) return moved;
  const body = w.body(d.loc);
  if (d.where === "end" && body.isEmpty()) fillEmpty(w, d.loc, id);
  for (const s of moved.filter((x) => x.origin !== null))
    body.slots.splice(body.slots.indexOf(s), 1);
  body.place(d.where, moved);
  return null;
}
