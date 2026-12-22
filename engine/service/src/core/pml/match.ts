// Placeholder matching: a slide placeholder matches the layout placeholder of its idx, else the one of its type; a
// layout placeholder matches the master placeholder of its type, with ctrTitle as title and the content types as
// body. A slide placeholder its layout lacks is matched on the master by the same rule.
import type { PhType, PlaceholderName } from "@agentic-office/contracts";
import type { Box } from "@agentic-office/types";
import type {
  DeckModel,
  LayoutModel,
  MasterModel,
  PieceModel,
  PlaceholderModel,
  SlideModel,
} from "./model.ts";

export interface PhRef {
  readonly type: PhType;
  readonly idx: number;
}

const AS_BODY: ReadonlySet<PhType> = new Set([
  "subTitle",
  "obj",
  "chart",
  "tbl",
  "pic",
  "dgm",
  "media",
  "clipArt",
]);

/** The master placeholder type a layout placeholder of this type takes its look and place from. */
export function masterType(type: PhType): PhType {
  if (type === "ctrTitle") return "title";
  return AS_BODY.has(type) ? "body" : type;
}

export function layoutMatch(
  layout: { readonly placeholders: readonly PlaceholderModel[] },
  ph: PhRef,
): PlaceholderModel | null {
  // Two placeholders of one layout can share an idx (both absent, so 0): the one of the slide's type wins then.
  const same = (p: PlaceholderModel): boolean => masterType(p.type) === masterType(ph.type);
  return (
    layout.placeholders.find((p) => p.idx === ph.idx && same(p)) ??
    layout.placeholders.find((p) => p.idx === ph.idx) ??
    layout.placeholders.find((p) => p.type === ph.type) ??
    null
  );
}

export function masterMatch(
  master: { readonly placeholders: readonly PlaceholderModel[] },
  type: PhType,
): PlaceholderModel | null {
  const want = masterType(type);
  return master.placeholders.find((p) => masterType(p.type) === want) ?? null;
}

/** The layout and master placeholders a slide placeholder takes its look and place from, either null. */
export interface Matched {
  readonly layout: PlaceholderModel | null;
  readonly master: PlaceholderModel | null;
}

export function matchPlaceholder(
  layout: LayoutModel | null,
  master: MasterModel | null,
  ph: PhRef,
): Matched {
  const l = layout === null ? null : layoutMatch(layout, ph);
  const m = master === null ? null : masterMatch(master, l?.type ?? ph.type);
  return { layout: l, master: m };
}

/** A placeholder's inherited box: the layout's, else the master's. */
export function inheritedBox(
  m: Matched,
): { readonly box: Box; readonly from: "layout" | "master" } | null {
  if (m.layout?.box != null) return { box: m.layout.box, from: "layout" };
  if (m.master?.box != null) return { box: m.master.box, from: "master" };
  return null;
}

export function layoutOf(deck: DeckModel, slide: Pick<SlideModel, "layout" | "master">): LayoutModel | null {
  return masterOf(deck, slide)?.layouts.find((l) => l.part === slide.layout) ?? null;
}

export function masterOf(deck: DeckModel, slide: Pick<SlideModel, "master">): MasterModel | null {
  return deck.masters.find((m) => m.part === slide.master) ?? null;
}

/** A slide placeholder's name: its layout placeholder's, or its master's when the layout has no match. */
export function placeholderName(
  deck: DeckModel,
  slide: SlideModel,
  piece: PieceModel,
): PlaceholderName | null {
  if (piece.placeholder === null) return null;
  const m = matchPlaceholder(layoutOf(deck, slide), masterOf(deck, slide), piece.placeholder);
  return (m.layout ?? m.master)?.name ?? null;
}

/** Every slide placeholder that matches nothing on its layout or master. */
export function unmatchedPlaceholders(
  deck: DeckModel,
): { readonly slide: SlideModel; readonly piece: PieceModel }[] {
  const out: { slide: SlideModel; piece: PieceModel }[] = [];
  const walk = (slide: SlideModel, pieces: readonly PieceModel[]): void => {
    for (const p of pieces) {
      if (p.placeholder !== null) {
        const m = matchPlaceholder(layoutOf(deck, slide), masterOf(deck, slide), p.placeholder);
        if (m.layout === null && m.master === null) out.push({ slide, piece: p });
      }
      walk(slide, p.children);
    }
  };
  for (const s of deck.slides) walk(s, s.pieces);
  return out;
}
