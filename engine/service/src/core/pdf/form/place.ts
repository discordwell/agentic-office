// Printed text by place, in display space. `left`: the pieces on a widget's band back to the previous
// widget, the nearest reaching within LEFT_PT (dot leaders count as reaching), joined where they part by a word gap
// or a leader, with the lines of a label that wraps onto the band back to its item; a box's line number ("13") is
// read first with its line's words, and a margin's column of notes is no label. A box split in parts (dollars and
// cents, the three parts of a number) reads the label of its first part. `right`, for a button: its words after it on
// its band within RIGHT_PT, up to the next widget, and the lines they run on to. `above`: the nearest piece above
// that overlaps the widget (else its split box), within two line heights, with its label's lines above it and an item
// number before it. A piece a widget takes as its own words is not read from above or below. A label's several lines
// are read in place-lines.ts, captions below in place-captions.ts, table cells and ruled boxes in table.ts. The
// thresholds are inferred.
import type { Rect } from "@agentic-office/types";
import type { Piece } from "./page-text.ts";
import {
  firstSentence,
  ITEM,
  ITEM_ONLY,
  itemBefore,
  join,
  letters,
  LINE_NO,
  marginal,
  notes,
  numberFirst,
  runOn,
  same,
  upward,
  wrapAbove,
  wrapUp,
  YES_NO,
} from "./place-lines.ts";

export const LEFT_PT = 200;
export const RIGHT_PT = 150;
export const ABOVE_LINES = 2;
export const LINE = 1.2;
/** Parts of one split box sit this close on their band. */
export const GROUP_GAP = 16;
/** A capital alone, as a button's "M" beside another's "F". */
const LETTER = /^\p{Lu}$/u;
export const JOIN_EM = 2;
export const LED_EM = 4;
/** Words farther than this many ems from a box may be a margin's notes. */
export const MARGIN_EM = 3;
/** A line number this close to its box, in ems, is the box's line number. */
export const NUMBER_EM = 2;
/** A caption hangs under a rule or a box within this many ems. */
export const HANG_GAP_EM = 0.6;

export type PlaceSource = "left" | "right" | "above" | "cell" | "grid" | "below";
export interface PlaceWidget {
  readonly rect: Rect;
  readonly button: boolean;
}
export interface Found {
  readonly source: PlaceSource;
  readonly text: string;
  readonly pieces: readonly Piece[];
  /** How far the nearest piece is, and the rule's limit: past half of it, a label is not sure. */
  readonly distance: number;
  readonly limit: number;
  /** The size of the nearest piece's text. */
  readonly size: number;
}

export const height = (r: Rect): number => r.bottom - r.top;
export const inside = (p: Rect, r: Rect): boolean => {
  const x = (p.x0 + p.x1) / 2;
  const y = (p.top + p.bottom) / 2;
  return x > r.x0 && x < r.x1 && y > r.top && y < r.bottom;
};
/** Vertical overlap of at least half the shorter of the two. */
export const onBand = (p: Rect, r: Rect): boolean =>
  Math.min(p.bottom, r.bottom) - Math.max(p.top, r.top) >= 0.5 * Math.min(height(p), height(r));
export const overlapsX = (p: Rect, r: Rect): boolean =>
  Math.min(p.x1, r.x1) - Math.max(p.x0, r.x0) > 1;
/** A piece set right under an edge, within HANG_GAP_EM, over it. */
export const hangs = (edge: Rect, q: Piece): boolean =>
  q.rect.top - edge.bottom >= -1 &&
  q.rect.top - edge.bottom <= HANG_GAP_EM * q.size + 1 &&
  overlapsX(q.rect, edge);
export function found(
  source: PlaceSource,
  pieces: readonly Piece[],
  near: Piece,
  distance: number,
  limit: number,
): Found {
  return {
    source,
    text: join(pieces),
    pieces,
    distance: Math.max(0, distance),
    limit,
    size: near.size,
  };
}

export class PagePlaces {
  readonly pieces: readonly Piece[];
  readonly widgets: readonly PlaceWidget[];
  readonly boxes: readonly Rect[];
  readonly leaders: readonly Rect[];
  /** Pieces a widget reads as its own words. */
  readonly taken: Set<Piece> = new Set();
  /** Pieces a widget reads as its label from above, which no widget reads as a caption below. */
  readonly claimed: Set<Piece> = new Set();
  /** A button's "Yes" or "No" after it, or its letter beside another's, "H" and "M", which no box after it reads as its own words. */
  readonly options: Set<Piece> = new Set();

  /** pieces: the page's pieces outside every widget; boxes: its ruled rectangles, for `cell`; leaders: dot runs. */
  constructor(
    pieces: readonly Piece[],
    widgets: readonly PlaceWidget[],
    boxes: readonly Rect[],
    leaders: readonly Rect[] = [],
  ) {
    this.pieces = pieces;
    this.widgets = widgets;
    this.boxes = boxes;
    this.leaders = leaders;
    const letters: Piece[] = [];
    for (const w of widgets)
      for (const p of (w.button ? this.right(w)?.pieces : null) ?? []) {
        if (YES_NO.test(p.text)) this.options.add(p);
        if (LETTER.test(p.text)) letters.push(p);
      }
    const code = (p: Piece): number => p.text.charCodeAt(0);
    // Letters in a row, "A" and "B", are the items of a list, and the one before a box may be that box's own.
    for (const p of letters)
      if (letters.some((o) => o !== p && onBand(o.rect, p.rect) && Math.abs(code(o) - code(p)) > 1)) this.options.add(p);
  }

  /** Where a piece's words reach: to the end of the leaders that start right after them on their band. */
  reach(p: Piece): number {
    let reach = p.reach;
    for (let k = 0; k < 4; k++) {
      const next = this.leaders.find(
        (l) => onBand(l, p.rect) && l.x0 >= reach - 1 && l.x0 <= reach + 3 * p.size && l.x1 > reach,
      );
      if (next === undefined) break;
      reach = next.x1;
    }
    return reach;
  }

  band(w: PlaceWidget): PlaceWidget[] {
    return this.widgets.filter((o) => o !== w && onBand(o.rect, w.rect));
  }
  free(p: Piece): boolean {
    return !this.widgets.some((o) => onBand(o.rect, p.rect));
  }
  /** A blank inside a sentence: words after it on its band, and no caption's colon right before it. */
  inline(p: Piece): boolean {
    const blank = (o: PlaceWidget): boolean => {
      const band = this.pieces.filter((q) => onBand(q.rect, o.rect));
      const before = band
        .filter((q) => q.rect.x1 <= o.rect.x0 + 2)
        .sort((a, b) => a.rect.x1 - b.rect.x1)
        .at(-1);
      return band.some((q) => q.rect.x0 >= o.rect.x1 - 2) && before?.text.endsWith(":") !== true;
    };
    return this.widgets.every((o) => !onBand(o.rect, p.rect) || blank(o));
  }
  /**
   * The nearest widget before `w` on its band. It starts left of `w`: of two at one place with no width, as a form's
   * hidden fields, each ends within 2 pt of the other's start, and neither is before the other.
   */
  previous(w: PlaceWidget): PlaceWidget | null {
    let best: PlaceWidget | null = null;
    for (const o of this.band(w)) {
      const before = o.rect.x0 < w.rect.x0 && o.rect.x1 <= w.rect.x0 + 2;
      if (before && (best === null || o.rect.x1 > best.rect.x1)) best = o;
    }
    return best;
  }
  /** The parts of the split box `w` belongs to, left to right: same height, each close after the one before. */
  group(w: PlaceWidget): PlaceWidget[] {
    const out = [w];
    for (let at = this.previous(w); at !== null; at = this.previous(at)) {
      const head = out[0] as PlaceWidget;
      if (head.rect.x0 - at.rect.x1 > GROUP_GAP || Math.abs(height(at.rect) - height(w.rect)) > 3)
        break;
      out.unshift(at);
    }
    return out;
  }

  /**
   * The pieces between the previous widget on the band and `w`, left to right; running text is no label, unless it
   * runs up to a button set in its sentence ("the patient ( [ ] was / [ ] will be)").
   */
  private before(w: PlaceWidget): Piece[] {
    const prev = this.previous(w)?.rect.x1 ?? -Infinity;
    const inline = (p: Piece): boolean => w.button && w.rect.x0 - this.reach(p) <= JOIN_EM * p.size;
    return this.pieces
      .filter(
        (p) =>
          (!p.inPara || inline(p)) &&
          onBand(p.rect, w.rect) &&
          p.rect.x1 <= w.rect.x0 + 2 &&
          p.rect.x0 >= prev - 2 &&
          (w.button || !this.options.has(p)),
      )
      .sort((a, b) => a.rect.x0 - b.rect.x0);
  }

  /**
   * `across`: words that continue a line past the previous box (a line number alone by an amount box after an entry
   * box, ", 20" after a date) are read with the words before that box, one box back.
   */
  left(w: PlaceWidget, across: boolean = true): Found | null {
    const on = this.before(w).filter(
      (p) =>
        (w.rect.x0 - this.reach(p) <= MARGIN_EM * p.size || !marginal(this, p)) &&
        (w.button || !notes(this, p)),
    );
    const nearest = on.at(-1);
    if (nearest === undefined || w.rect.x0 - this.reach(nearest) > LEFT_PT) return null;
    const distance = w.rect.x0 - this.reach(nearest);
    // A box's line number, set right by it, is read with its line's words however far they end.
    const number = !w.button && LINE_NO.test(nearest.text) && distance <= NUMBER_EM * nearest.size;
    const run = this.runOf(on, number ? w.rect.x0 - LEFT_PT : null);
    const prev = this.previous(w);
    const goesOn = run.length === 1 && (number || nearest.text.startsWith(","));
    const words = across && goesOn && prev !== null ? this.left(prev, false) : null;
    if (words !== null && letters(words.text) >= 2) {
      const pieces = number ? [nearest, ...words.pieces] : [...words.pieces, nearest];
      return found("left", pieces, nearest, distance, LEFT_PT);
    }
    const first = run[0] as Piece;
    // "8b through 10, and go to line 11" refers to an item mid-sentence; its label starts lines above.
    const refers = /^\p{Ll}/u.test(first.text.replace(ITEM, ""));
    const opens = (ITEM.test(first.text) && !refers) || ITEM_ONLY.test(first.text);
    const pieces = [...(opens ? [] : wrapAbove(this, first, !w.button)), ...run];
    return found("left", w.button ? pieces : numberFirst(pieces), nearest, distance, LEFT_PT);
  }

  /**
   * The pieces that join the last of `on` into one run, walking left across word gaps and leaders. `number`: the last
   * is a box's line number, which joins its line's words however far they end, if they end past this x.
   */
  private runOf(on: readonly Piece[], number: number | null): Piece[] {
    const run = [on.at(-1) as Piece];
    for (let i = on.length - 2; i >= 0; i--) {
      const p = on[i] as Piece;
      const next = run[0] as Piece;
      const led = next.led && next.line === p.line;
      // After a leader, a line number sits in its own column a little apart from the dots.
      const gap = this.reach(p) > p.rect.x1 ? LED_EM : JOIN_EM;
      const numbered = number !== null && run.length === 1 && this.reach(p) >= number;
      if (!led && !numbered && next.rect.x0 - this.reach(p) > gap * p.size) break;
      run.unshift(p);
    }
    return run;
  }

  /** A part of a split box with no words of its own reads its first part's. */
  groupLeft(w: PlaceWidget): Found | null {
    const head = this.group(w)[0];
    return head === undefined || head === w ? null : this.left(head);
  }

  /** The widget that starts next after `x` on `w`'s band. */
  private nextAfter(w: PlaceWidget, x: number): PlaceWidget | undefined {
    return this.band(w)
      .filter((o) => o.rect.x0 >= x - 2)
      .sort((a, b) => a.rect.x0 - b.rect.x0)[0];
  }

  /**
   * A button's words after it, up to the next widget, with the line they run on from and the lines they run on to. A
   * text box in their sentence is a blank read across: "I authorize [ERO firm name] to enter or generate my PIN".
   */
  right(w: PlaceWidget): Found | null {
    const r = w.rect;
    const box = this.nextAfter(w, r.x1);
    const next = box?.rect.x0 ?? Infinity;
    const on = this.pieces
      .filter((p) => onBand(p.rect, r) && p.rect.x0 >= r.x1 - 2 && p.rect.x1 <= next + 2)
      .sort((a, b) => a.rect.x0 - b.rect.x0);
    const first = on[0];
    if (first === undefined || first.rect.x0 - r.x1 > RIGHT_PT) return null;
    // Words set on two lines of the band read line by line, though the second line starts left of the first.
    const run = this.runAfter(on, r, box).sort((a, b) =>
      onBand(a.rect, b.rect) ? a.rect.x0 - b.rect.x0 : a.rect.top - b.rect.top,
    );
    // A form number ("709") names its box, as a line number does not; a lone letter does when it sits nearer this
    // box than the next.
    const text = join(run);
    const named =
      letters(text) >= 2 ||
      /^\d{3,}$/u.test(text) ||
      (letters(text) === 1 && first.rect.x0 - r.x1 < next - first.rect.x1);
    if (!named) return null;
    const ends = /[.:?!)]$/u.test(text);
    const lines = [...wrapUp(this, first), ...run, ...(ends ? [] : runOn(this, first, run))];
    return found("right", lines, first, first.rect.x0 - r.x1, RIGHT_PT);
  }

  /**
   * The words of `on` that join its first into one run, less an item set right before the next button ("1 [ ] 8814 2
   * [ ] 4972": the "2" is that button's); with the words a text box in their sentence breaks off, read across it, else
   * the run's first sentence when a widget follows.
   */
  private runAfter(on: readonly Piece[], r: Rect, box: PlaceWidget | undefined): Piece[] {
    const next = box?.rect.x0 ?? Infinity;
    const run = [on[0] as Piece];
    for (const p of on.slice(1)) {
      if (p.rect.x0 - this.reach(run.at(-1) as Piece) > JOIN_EM * p.size) break;
      run.push(p);
    }
    if (run.length > 1 && box?.button === true && ITEM_ONLY.test(run.at(-1)?.text ?? "")) run.pop();
    const last = run.at(-1) as Piece;
    const resume =
      box === undefined || box.button || next - this.reach(last) > JOIN_EM * last.size
        ? undefined
        : this.pieces.find(
            (p) =>
              onBand(p.rect, r) &&
              p.rect.x0 >= box.rect.x1 - 2 &&
              p.rect.x0 - box.rect.x1 <= JOIN_EM * p.size &&
              /^\p{Ll}/u.test(p.text),
          );
    if (resume !== undefined && !/[.:?!)]$/u.test(join(run))) return [...run, resume];
    return Number.isFinite(next) ? firstSentence(run) : run;
  }

  /**
   * The first button of `w`'s row: walking left through buttons whose own words, and item letters, are all that
   * stand between them. null when `w` is the only button of its row.
   */
  rowStart(w: PlaceWidget): PlaceWidget | null {
    if (!this.band(w).some((o) => o.button)) return null;
    let at = w;
    for (let k = 0; k < 16; k++) {
      const prev = this.previous(at);
      const between = this.before(at);
      const own = prev?.button === true ? (this.right(prev)?.pieces ?? []) : null;
      const theirs = (p: Piece): boolean =>
        ITEM_ONLY.test(p.text) || (own ?? []).some((q) => same(p, q));
      if (prev === null || own === null || !between.every(theirs)) break;
      at = prev;
    }
    return at;
  }

  /** The words before a row of buttons: the text before its first button, less that button's item ("1 [ ]"). */
  lead(w: PlaceWidget): Found | null {
    const start = this.rowStart(w);
    const words = start === null ? null : this.left(start);
    const last = words?.pieces.at(-1);
    if (words === null || last === undefined || !ITEM_ONLY.test(last.text)) return words;
    const rest = words.pieces.slice(0, -1);
    const near = rest.at(-1);
    return near === undefined
      ? null
      : found("left", rest, near, start === null ? 0 : start.rect.x0 - near.rect.x1, LEFT_PT);
  }

  /** The nearest free piece above `r` that overlaps it, within `lines` line heights, with its label's lines. */
  above(r: Rect, lines: number = ABOVE_LINES): Found | null {
    let best: Piece | null = null;
    let dist = Infinity;
    for (const p of this.pieces) {
      if (this.taken.has(p) || p.rect.bottom > r.top + 2 || !overlapsX(p.rect, r)) continue;
      const d = r.top - p.rect.bottom;
      if (d <= lines * LINE * p.size && d < dist) {
        best = p;
        dist = d;
      }
    }
    if (best === null) return null;
    const label = [...upward(this, best), best];
    const item = itemBefore(this, label[0] as Piece);
    return found(
      "above",
      item === null ? label : [item, ...label],
      best,
      dist,
      lines * LINE * best.size,
    );
  }

  /**
   * A widget's label from above: over the widget itself, else over the whole of its split box, when every part that
   * has a label of its own above it has that one. Cells of a table row also sit close, and each has its own header.
   */
  aboveOf(w: PlaceWidget, lines: number = ABOVE_LINES): Found | null {
    const own = this.above(w.rect, lines);
    if (own !== null) return own;
    const parts = this.group(w);
    const head = parts[0];
    if (head === undefined || parts.length < 2) return null;
    const whole = this.above({ ...w.rect, x0: head.rect.x0 }, lines);
    const label = whole?.pieces.at(-1);
    const others = parts.flatMap((p) => {
      const o = p === w ? null : this.above(p.rect, lines);
      return o === null ? [] : [o.pieces.at(-1)];
    });
    return whole !== null && others.every((o) => o === label) ? whole : null;
  }
}
