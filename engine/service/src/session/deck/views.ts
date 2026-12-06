// A draft's slides as a read shows them, for the receipts, refusals and card: each piece's label, its boxes'
// summaries and facts, each paragraph's words in the one line notation with their marks, and the ⚑ each holds, so
// a result says of a unit what a read of it says.
import type {
  DeckFlag,
  DeckViewSwitches,
  FontMetricsSource,
  ParagraphView,
  PieceView,
  SlideView,
} from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { slideGeometry, slideView, viewEnv, type DeckState } from "../../core/pieces/index.ts";

export interface ShownUnit {
  readonly slide: SlideView;
  readonly piece: PieceView | null;
  /** The piece's top piece, for a member. */
  readonly top: PieceView | null;
  readonly paragraph: ParagraphView | null;
  /** Its paragraph's 1-based place in its body. */
  readonly nth: number;
}

export class Shown {
  private readonly views = new Map<number, SlideView>();
  private readonly units = new Map<AnchorId, ShownUnit>();
  private readonly state: DeckState;
  private readonly switches: DeckViewSwitches;
  private readonly fonts: FontMetricsSource;
  constructor(state: DeckState, switches: DeckViewSwitches, fonts: FontMetricsSource) {
    this.state = state;
    this.switches = switches;
    this.fonts = fonts;
  }

  /** Slide n (from 1) as a read shows it. */
  slide(n: number): SlideView | null {
    const hit = this.views.get(n);
    if (hit !== undefined) return hit;
    const s = this.state.deck.slides[n - 1];
    if (s === undefined) return null;
    const env = viewEnv(this.state, { switches: this.switches });
    const g = slideGeometry(this.state.deck, s, n, this.fonts, (path) =>
      env.bound.anchorOf(s.key, path.length > 1 ? "member" : "piece", path),
    );
    const v = slideView(env, s, n, g);
    this.views.set(n, v);
    this.index(v);
    return v;
  }

  private index(v: SlideView): void {
    const put = (a: AnchorId | null, u: ShownUnit): void => {
      if (a !== null && !this.units.has(a)) this.units.set(a, u);
    };
    const walk = (p: PieceView, top: PieceView): void => {
      put(p.anchor, { slide: v, piece: p, top, paragraph: null, nth: 0 });
      let nth = 0;
      for (const unit of p.units) {
        put(unit.anchor, {
          slide: v,
          piece: p,
          top,
          paragraph: unit.paragraphs[0] ?? null,
          nth: nth + 1,
        });
        for (const para of unit.paragraphs)
          put(para.anchor, { slide: v, piece: p, top, paragraph: para, nth: ++nth });
      }
      for (const row of p.table ?? [])
        for (const c of row) put(c.anchor, { slide: v, piece: p, top, paragraph: null, nth: 0 });
      for (const c of p.children) walk(c, top);
    };
    for (const p of v.pieces) walk(p, p);
    put(v.notes.anchor, { slide: v, piece: null, top: null, paragraph: null, nth: 0 });
    v.notes.paragraphs.forEach((para, i) =>
      put(para.anchor, { slide: v, piece: null, top: null, paragraph: para, nth: i + 1 }),
    );
    put(v.anchor, { slide: v, piece: null, top: null, paragraph: null, nth: 0 });
  }

  /** The unit an anchor names, on slide n or on any slide. */
  unit(anchor: AnchorId, n?: number): ShownUnit | null {
    const hit = this.units.get(anchor);
    if (hit !== undefined) return hit;
    const count = this.state.deck.slides.length;
    for (const i of n === undefined ? Array.from({ length: count }, (_, k) => k + 1) : [n]) {
      this.slide(i);
      const u = this.units.get(anchor);
      if (u !== undefined) return u;
    }
    return null;
  }

  /** A paragraph's or a one-paragraph piece's or cell's words as the line prints them, marks included. */
  words(anchor: AnchorId): string | null {
    const u = this.unit(anchor);
    if (u === null) return null;
    if (u.paragraph !== null) return u.paragraph.text;
    const one = u.piece?.units.length === 1 ? u.piece.units[0]?.paragraphs : undefined;
    if (one !== undefined && one.length === 1) return one[0]?.text ?? null;
    const cell = u.piece?.table?.flat().find((c) => c.anchor === anchor);
    return cell?.text ?? null;
  }

  /** Every ⚑ a slide holds, by the anchor it is on. */
  flags(n: number): Map<AnchorId, readonly DeckFlag[]> {
    const out = new Map<AnchorId, readonly DeckFlag[]>();
    const v = this.slide(n);
    const walk = (p: PieceView): void => {
      if (p.flags.length > 0) out.set(p.anchor, p.flags);
      for (const u of p.units)
        for (const para of u.paragraphs)
          if (para.flags.length > 0 && para.anchor !== null) out.set(para.anchor, para.flags);
      p.children.forEach(walk);
    };
    v?.pieces.forEach(walk);
    return out;
  }
}
