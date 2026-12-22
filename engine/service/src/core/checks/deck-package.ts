// The deck's package check, read from the draft's model and parts, never from the receipts: slide ids valid, no shape
// id repeated on a slide where the base did not repeat it, every slide's layout and notes linked both ways, every
// animation target and paragraph range resolving, every section entry a slide of the deck, no chart, SmartArt or OLE
// part newly shared by two slides, and every part with a content type.
import type { DeckStatement } from "@agentic-office/contracts";
import type { SlideKey } from "@agentic-office/types";
import { packagePart, packageParts, partKey, relationshipsOf } from "../opc/index.ts";
import type { DeckState as WholeState } from "../pieces/index.ts";
import type { PieceModel, SlideModel } from "../pml/index.ts";
import { statedSlideIds } from "../pml/presentation.ts";

const MAX_ID = 2 ** 31;
const SHARED_KINDS = new Set(["chart", "smartart", "ole"]);

function ids(pieces: readonly PieceModel[]): number[] {
  return pieces.flatMap((p) => [p.fileId, ...ids(p.children)]);
}
const repeated = (xs: readonly number[]): Set<number> =>
  new Set(xs.filter((x, i) => xs.indexOf(x) !== i));

/** What a statement reads: no anchor, so a file ao never opened can be checked. */
type DeckState = Pick<WholeState, "doc" | "deck">;

function slideIds(s: DeckState): DeckStatement[] {
  const keys = statedSlideIds(s.doc, s.deck.part);
  return keys.flatMap((id, i): DeckStatement[] => {
    if (keys.indexOf(id) !== i) return [{ kind: "deck.slide_id_invalid", id, why: "duplicate" }];
    if (id < 256) return [{ kind: "deck.slide_id_invalid", id, why: "below_256" }];
    if (id >= MAX_ID) return [{ kind: "deck.slide_id_invalid", id, why: "too_large" }];
    return [];
  });
}

function shapeIds(base: DeckState, s: DeckState): DeckStatement[] {
  return s.deck.slides.flatMap((slide, i) => {
    const was = base.deck.slides.find((x) => x.key === slide.key);
    const before = was === undefined ? new Set<number>() : repeated(ids(was.pieces));
    return [...repeated(ids(slide.pieces))]
      .filter((id) => !before.has(id))
      .map((id): DeckStatement => ({ kind: "deck.shape_id_duplicate", slide: i + 1, id }));
  });
}

function links(s: DeckState, slide: SlideModel, n: number): DeckStatement[] {
  const out: DeckStatement[] = [];
  const layouts = new Set(s.deck.masters.flatMap((m) => m.layouts.map((l) => partKey(l.part))));
  if (!layouts.has(partKey(slide.layout)) || packagePart(s.doc, slide.layout) === undefined)
    out.push({ kind: "deck.layout_link_broken", slide: n });
  const notes = slide.notes;
  if (notes !== null) {
    const back = relationshipsOf(s.doc, notes.part).some(
      (r) => r.part !== null && partKey(r.part) === partKey(slide.part),
    );
    if (packagePart(s.doc, notes.part) === undefined || !back)
      out.push({ kind: "deck.notes_link_broken", slide: n });
  }
  return out;
}

function timing(slide: SlideModel, n: number): DeckStatement[] {
  const t = slide.timing;
  if (t === null) return [];
  const pieces = new Map<number, PieceModel>();
  const walk = (ps: readonly PieceModel[]): void => {
    for (const p of ps) {
      pieces.set(p.fileId, p);
      walk(p.children);
    }
  };
  walk(slide.pieces);
  const out: DeckStatement[] = [];
  for (const e of t.effects)
    for (const x of e.targets) {
      const p = pieces.get(x.spid);
      if (p === undefined) out.push({ kind: "deck.timing_target_missing", slide: n, spid: x.spid });
      else if (x.paragraphs !== null && x.paragraphs[1] >= (p.text?.paragraphs.length ?? 0))
        out.push({
          kind: "deck.text_range_invalid",
          slide: n,
          spid: x.spid,
          range: `${x.paragraphs[0]}-${x.paragraphs[1]}`,
        });
    }
  for (const m of t.media)
    if (!pieces.has(m.spid))
      out.push({ kind: "deck.timing_target_missing", slide: n, spid: m.spid });
  return out;
}

function sections(s: DeckState): DeckStatement[] {
  const keys = new Set<SlideKey>(s.deck.slides.map((x) => x.key));
  return s.deck.sections.flatMap((sec) =>
    sec.slides
      .filter((k) => !keys.has(k))
      .map((k): DeckStatement => ({ kind: "deck.section_orphan", section: sec.name, id: k })),
  );
}

function shared(base: DeckState, s: DeckState): DeckStatement[] {
  const before = new Map(base.deck.kept.map((k) => [partKey(k.part), k.slides.length]));
  return s.deck.kept.flatMap((k): DeckStatement[] => {
    if (!SHARED_KINDS.has(k.kind) || k.slides.length < 2) return [];
    if ((before.get(partKey(k.part)) ?? 0) >= k.slides.length) return [];
    const slides = k.slides.map((key) => s.deck.slides.findIndex((x) => x.key === key) + 1);
    return [{ kind: "deck.graphic_shared", part: k.part, slides }];
  });
}

const contentTypes = (s: DeckState): DeckStatement[] =>
  packageParts(s.doc)
    .filter((p) => p.contentType === null && !/\.rels$|^\/?\[Content_Types\]\.xml$/iu.test(p.name))
    .map((p): DeckStatement => ({ kind: "deck.content_type_missing", part: p.name }));

export function deckPackageStatements(base: DeckState, s: DeckState): DeckStatement[] {
  return [
    ...slideIds(s),
    ...shapeIds(base, s),
    ...s.deck.slides.flatMap((slide, i) => [...links(s, slide, i + 1), ...timing(slide, i + 1)]),
    ...sections(s),
    ...shared(base, s),
    ...contentTypes(s),
  ];
}
