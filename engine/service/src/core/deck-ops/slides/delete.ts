// delete_slide: every deck reference holder (deck-refs/holders-list.ts) answers the slide's delete, the slide part's
// own as going with the slide, and slide_links, sections and custom_shows with the edits that take the slide out of
// the parts that stay; then its p:sldId and every relationship of presentation.xml that reaches it go, and the
// package's reference count takes the slide part, its notes, its comments and every part only it used. A slide that
// is still reached after all that is named by something no holder reads, and the delete refuses rather than leave it
// half deleted.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, OpId, PartName, SlideOp } from "@agentic-office/types";
import { DECK_HOLDERS, SLIDE_HOLDERS } from "../../deck-refs/holders-list.ts";
import {
  combineEdits,
  holdersFor,
  type SlideChange,
  type TokenEdit,
} from "../../deck-refs/holders.ts";
import type { PartTokenEdit, SlideDeleted } from "../../deck-refs/slide-holders.ts";
import { zoomsTo } from "../../deck-refs/slide-links.ts";
import { packagePart, partKey, relationshipsOf } from "../../opc/index.ts";
import { fault, type SlideChain } from "./chain.ts";
import { idSplices, slideEntry } from "./pres.ts";
import { slideAt } from "./resolve.ts";

type Delete = Extract<SlideOp, { op: "delete_slide" }>;

interface Answer {
  readonly edits: PartTokenEdit[];
  readonly unrelate: { source: PartName; id: string }[];
  readonly removed: string[];
  readonly changed: AnchorId[];
}

/** Every holder's answer to the slide's delete, the slide part's through the registry and the slide-level ones here. */
function answers(chain: SlideChain, d: SlideDeleted): Answer | RefusalReason {
  const found = holdersFor(["slide_deleted"], DECK_HOLDERS);
  if (!found.ok) return fault(`no holder of ${found.missing.join(", ")}`);
  const change: SlideChange = {
    op: 0 as OpId,
    slide: d.slide,
    t: chain.plan().tokens(d.slide.part),
    deleted: [],
    bodies: [],
    slideDeleted: true,
  };
  const ctx = {
    doc: d.state.doc,
    bound: d.bound,
    removed: new Set<number>(),
    anchorOfId: () => null,
  };
  const out: Answer = { edits: [], unrelate: [], removed: [], changed: [] };
  for (const h of found.holders) {
    const own = SLIDE_HOLDERS.find((x) => x.kind === h.kind);
    if (own === undefined) {
      const r = h.rewrite(ctx, change);
      if (!r.ok) return r.reason;
      continue;
    }
    const r = own.deleted(d);
    if (!r.ok) return r.reason;
    out.edits.push(...r.edits);
    out.unrelate.push(...r.unrelate);
    out.removed.push(...r.removed);
    out.changed.push(...r.changed);
  }
  return out;
}

/** Under links: "remove", each zoom that shows the slide deleted whole by core/deck-write, before the slide goes. */
function dropZooms(chain: SlideChain, d: SlideDeleted, id: OpId): RefusalReason | null {
  const zooms = d.links === "remove" ? zoomsTo(d) : [];
  if (zooms.length === 0) return null;
  const targets = zooms.map((z) => ({ anchor: z.anchor, expect: z.name }));
  const r = chain.write([{ op: "delete_units", targets }], id);
  if (r !== null) return r;
  for (const z of zooms)
    chain.removedWith.push(
      `the zoom "${z.name}" on slide ${d.before(z.slide)}, which showed slide ${d.number}`,
    );
  return null;
}

export function deleteSlide(chain: SlideChain, op: Delete, id: OpId): RefusalReason | null {
  const first = slideAt(chain.bound(), op.slide, null);
  if (!first.ok) return first.reason;
  const zoomed = dropZooms(
    chain,
    {
      state: chain.state,
      bound: chain.bound(),
      slide: first.value.slide,
      anchor: op.slide,
      number: chain.before(first.value.index + 1),
      before: (n) => chain.before(n),
      links: op.links,
    },
    id,
  );
  if (zoomed !== null) return zoomed;
  const bound = chain.bound();
  const at = slideAt(bound, op.slide, null);
  if (!at.ok) return at.reason;
  const { slide } = at.value;
  const number = chain.before(at.value.index + 1);
  const deck = chain.state.deck;
  const d: SlideDeleted = {
    state: chain.state,
    bound,
    slide,
    anchor: op.slide,
    number,
    before: (n) => chain.before(n),
    links: op.links,
  };
  const a = answers(chain, d);
  if ("code" in a) return a;
  const plan = chain.plan();
  const main = deck.part;
  const entry = slideEntry(plan.tokens(main), slide.key);
  if (entry === undefined) return fault(`slide ${slide.key} has no p:sldIdLst entry`);
  const byPart = new Map<string, { part: PartName; edits: TokenEdit[] }>();
  for (const e of [...a.edits, { part: main, edit: { remove: entry } }]) {
    const k = partKey(e.part);
    byPart.set(k, { part: e.part, edits: [...(byPart.get(k)?.edits ?? []), e.edit] });
  }
  for (const { part, edits } of byPart.values())
    for (const s of combineEdits(plan.tokens(part), edits)) plan.splice(part, s);
  for (const s of idSplices(plan.tokens(main), entry)) plan.splice(main, s);
  for (const u of a.unrelate) plan.unrelate(u.source, u.id);
  for (const r of relationshipsOf(chain.state.doc, main))
    if (r.part !== null && partKey(r.part) === partKey(slide.part)) plan.unrelate(main, r.id);
  const s = chain.step(plan, () => ({
    moved: [],
    made: [],
    slides: [],
    removed: [{ op: id, anchor: op.slide }],
  }));
  if (!s.ok) return s.reason;
  if (packagePart(chain.state.doc, slide.part) !== undefined)
    return {
      code: "would_break_links",
      slide: op.slide,
      links: [{ from: op.slide, slide: number, kind: "unknown_extension" }],
    };
  const notes = slide.notes === null ? null : partKey(slide.notes.part);
  chain.removedWith.push(
    ...a.removed,
    ...s.unreached
      .filter((p) => partKey(p) !== partKey(slide.part))
      .map((p) =>
        partKey(p) === notes ? `the notes of slide ${number}` : `${p}, which nothing else used`,
      ),
  );
  for (const c of a.changed) chain.name({ op: id, anchor: c, kind: kindOf(chain, c), box: null });
  chain.order = chain.order.filter((x) => x !== op.slide);
  chain.row(id, op.slide, "deleted");
  return null;
}

function kindOf(
  chain: SlideChain,
  anchor: AnchorId,
): SlideDeleted["bound"]["nodes"][number]["kind"] {
  return chain.bound().nodeOf(anchor)?.kind ?? "paragraph";
}
