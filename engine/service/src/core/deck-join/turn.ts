// A comparison as `join` walks it: from the file both come from to the other, whichever way round it was made, and
// with what a person changed alone, without a program's own spelling. Each difference keeps the act it is part of.
import { Acts, type Act } from "../deck-compare/acts.ts";
import type { FigureDiff } from "../deck-compare/chart.ts";
import type { CommentDiff } from "../deck-compare/comments.ts";
import { turnedProp, type PropDiff } from "../deck-compare/ctx.ts";
import type { DeckDiff } from "../deck-compare/deck.ts";
import type { GroundDiff } from "../deck-compare/ground.ts";
import type { PieceAt } from "../deck-compare/pair-pieces.ts";
import type { PieceDiff, SheetDiff } from "../deck-compare/pieces.ts";
import type { SlideDiff } from "../deck-compare/slides.ts";
import type { CellDiff, Lines, TableDiff } from "../deck-compare/table.ts";
import type { BodyDiff, LookDiff, ParaPair } from "../deck-compare/text.ts";
import type { Region } from "../ops/diff.ts";

export interface Walked {
  readonly diff: DeckDiff;
  readonly acts: Acts;
}

const swapped = <K, V>(m: ReadonlyMap<K, V>): Map<V, K> => new Map([...m].map(([k, v]) => [v, k] as const));

/** The regions that give `now` back as `was`: each where its words stand in `now`, with what stood there. */
function regionsBack(regions: readonly Region[], was: string): Region[] {
  let shift = 0;
  return regions.map((r) => {
    const from = r.from + shift;
    shift += r.text.length - (r.to - r.from);
    return { from, to: from + r.text.length, text: was.slice(r.from, r.to) };
  });
}

/** `words`: a paragraph's words in the comparison's first deck, by the body's own difference. */
export function walked(d: DeckDiff, acts: Acts, turned: boolean, words: (d: BodyDiff, a: number) => string): Walked {
  const out = new Acts();
  const keep = (was: object, now: object, parts: readonly (readonly [string, string])[]): void => {
    for (const [from, to] of parts) {
      const act: Act | undefined = acts.of(was, from);
      if (act !== undefined) out.add(now, to, act);
    }
  };
  const numbered = (was: object, now: object, gone: readonly number[], added: readonly number[]): void => {
    keep(was, now, gone.map((n) => [`gone ${n}`, turned ? `added ${n}` : `gone ${n}`] as const));
    keep(was, now, added.map((n) => [`added ${n}`, turned ? `gone ${n}` : `added ${n}`] as const));
  };
  const prop = <T extends PropDiff>(p: T): T => (turned ? turnedProp(p) : p);
  const props = (ps: readonly PropDiff[]): PropDiff[] => ps.filter((p) => d.ctx.isChange(p)).map(prop);

  const body = (b: BodyDiff): BodyDiff => {
    const made: BodyDiff = {
      pairs: b.pairs.map((k): ParaPair => {
        const looks = k.looks.filter((l) => d.ctx.isChange(l)).map((l): LookDiff => (turned ? { ...prop(l), from: l.fromB, to: l.fromB + (l.to - l.from), fromB: l.from } : l));
        const pair: ParaPair = turned
          ? { a: k.b, b: k.a, moved: k.moved, regions: k.regions.length === 0 ? [] : regionsBack(k.regions, words(b, k.a)), looks, props: props(k.props) }
          : { ...k, looks, props: props(k.props) };
        keep(k, pair, [["moved", "moved"], ["text", "text"], ["format", "format"]]);
        return pair;
      }),
      gone: turned ? b.added : b.gone,
      added: turned ? b.gone : b.added,
      cuts: turned ? b.cuts.map((c) => ({ a: c.b, b: c.a })) : b.cuts,
    };
    numbered(b, made, b.gone, b.added);
    return made;
  };
  const lines = (l: Lines): Lines => {
    const moved = turned ? new Set([...l.moved].map((n) => l.pairs.get(n) ?? 0)) : l.moved;
    const made: Lines = turned ? { pairs: swapped(l.pairs), moved, gone: l.added, added: l.gone } : { ...l };
    numbered(l, made, l.gone, l.added);
    keep(l, made, [...l.moved].map((n) => [`moved ${n}`, `moved ${turned ? (l.pairs.get(n) ?? 0) : n}`] as const));
    return made;
  };
  const table = (t: TableDiff): TableDiff => ({
    rows: lines(t.rows),
    cols: lines(t.cols),
    cells: t.cells.map((c): CellDiff => {
      const made: CellDiff = { ...(turned ? { row: c.rowB, col: c.colB, rowB: c.row, colB: c.col } : c), body: body(c.body), props: props(c.props) };
      keep(c, made, [["text", "text"], ["format", "format"], ["joined", "joined"]]);
      return made;
    }),
    props: props(t.props),
    widths: d.ctx.rewritten ? [] : turned ? t.widths.map((n) => t.cols.pairs.get(n) ?? 0) : t.widths,
    heights: d.ctx.rewritten ? [] : turned ? t.heights.map((n) => t.rows.pairs.get(n) ?? 0) : t.heights,
  });
  const figure = (f: FigureDiff): FigureDiff => {
    const made = turned ? { ...f, a: f.b, b: f.a } : { ...f };
    keep(f, made, [["figures", "figures"]]);
    return made;
  };
  const piece = (p: PieceDiff): PieceDiff => {
    const made: PieceDiff = {
      a: turned ? p.b : p.a,
      b: turned ? p.a : p.b,
      moved: p.moved,
      place: p.place,
      props: props(p.props),
      alt: p.alt,
      diagram: p.diagram === null || !turned ? p.diagram : [p.diagram[1], p.diagram[0]],
      body: p.body === null ? null : body(p.body),
      table: p.table === null ? null : table(p.table),
      chart: p.chart === null ? null : { ...p.chart, ...(turned ? { part: p.chart.partB, partB: p.chart.part, a: p.chart.b, b: p.chart.a } : {}), figures: p.chart.figures.map(figure), looks: props(p.chart.looks) },
    };
    keep(p, made, ["moved", "place", "alt", "format", "diagram"].map((x) => [x, x] as const));
    return made;
  };
  const sheet = (s: SheetDiff): SheetDiff => {
    const at = (ps: readonly PieceAt[], from: string, to: string): void => {
      for (const p of ps) keep(p, p, [[from, to]]);
    };
    at(s.gone, "gone", turned ? "added" : "gone");
    at(s.added, "added", turned ? "gone" : "added");
    return { pairs: turned ? swapped(s.pairs) : s.pairs, pieces: s.pieces.map(piece), gone: turned ? s.added : s.gone, added: turned ? s.gone : s.added, redrawn: s.redrawn, names: turned ? [s.names[1], s.names[0]] : s.names };
  };
  const slide = (s: SlideDiff): SlideDiff => {
    const notes = typeof s.notes === "string" ? (!turned ? s.notes : s.notes === "added" ? "gone" : "added") : s.notes === null ? null : body(s.notes);
    const comments = s.comments.map((c): CommentDiff => {
      const made = turned ? { a: c.b, b: c.a } : { ...c };
      keep(c, made, [["comment", "comment"]]);
      return made;
    });
    const made: SlideDiff = { ...(turned ? { a: s.b, b: s.a } : { a: s.a, b: s.b }), moved: s.moved, props: props(s.props), sheet: sheet(s.sheet), notes, comments };
    keep(s, made, ["moved", "format", "notes"].map((x) => [x, x] as const));
    return made;
  };
  const ground = (g: GroundDiff): GroundDiff => {
    const made: GroundDiff = { ...g, ...(turned ? { part: g.partB, partB: g.part } : {}), props: props(g.props), sheet: g.sheet === null ? null : sheet(g.sheet) };
    keep(g, made, [["ground", "ground"]]);
    return made;
  };
  const deckProps = d.props.filter((p) => d.ctx.isChange(p)).map((p) => {
    const made = turned ? prop(p) : { ...p };
    keep(p, made, [["deck", "deck"]]);
    return made;
  });
  const diff: DeckDiff = {
    ctx: turned ? d.ctx.turned() : d.ctx,
    slidePairs: turned ? swapped(d.slidePairs) : d.slidePairs,
    slides: d.slides.map(slide),
    gone: turned ? d.added : d.gone,
    added: turned ? d.gone : d.added,
    grounds: turned ? { masters: swapped(d.grounds.masters), layouts: swapped(d.grounds.layouts) } : d.grounds,
    standing: d.standing.map(ground),
    props: deckProps,
  };
  numbered(d, diff, d.gone, d.added);
  return { diff, acts: out };
}
