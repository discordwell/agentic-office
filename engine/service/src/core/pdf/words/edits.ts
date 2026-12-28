// The show operators a page's laid lines change, each with how far every glyph of it moves, which go, and the new
// letters it draws; and the marks round them that say the old words.
import type { ObjectDoc } from "../objects/index.ts";
import type { Show } from "../content/walk.ts";
import { contentStreams } from "../read/pages.ts";
import type { DrawnGlyph } from "./drawn.ts";
import type { NewWords } from "./lay.ts";
import type { Letter } from "./onlines.ts";
import { spaceOf, type LineChange, type Page } from "./page.ts";
import { unsaid } from "./said-text.ts";
import type { ShowEdit, Splice } from "./write.ts";

/** A change of show operators as lines add to it. */
export type Edits = Map<Show, { moves: (number | null)[]; settled: Set<number>; puts: ShowEdit["puts"][number][] }>;

const editOf = (edits: Edits, show: Show): NonNullable<ReturnType<Edits["get"]>> => {
  const had = edits.get(show) ?? { moves: show.glyphs.map(() => 0), settled: new Set(), puts: [] };
  edits.set(show, had);
  return had;
};

/** New words as the show operator of `like`'s glyph `g` draws them. */
function putWords(p: Page, c: LineChange, w: NewWords, g: DrawnGlyph, edits: Edits): void {
  const at = spaceOf(p, [{ ...(c.line.letters[w.like] as Letter), glyphs: [g] }], c.dir);
  const [unit, from] = [at.unit(0), at.start[0] ?? 0];
  // A shadow's words stand off the words they shade as far as its letters do.
  const off = from - (c.space.start[w.like] ?? 0);
  const x0 = (g.show.glyphs[g.k]?.x ?? 0) - from / unit;
  const own = w.font === g.show.state.font;
  editOf(edits, g.show).puts.push({
    before: w.like === w.before - 1 && c.laid.moves[w.like] !== null ? g.k + 1 : g.k,
    own,
    font: w.font,
    narrow: w.narrow,
    letters: w.letters.map((l) => ({ code: l.code, x: x0 + (l.at + off) / unit })),
  });
}

/** Adds a laid line to its show operators, each layer of its letters alike. */
export function addLine(p: Page, c: LineChange, edits: Edits): void {
  c.line.letters.forEach((l, k) => {
    const move = c.laid.moves[k] ?? null;
    for (const g of l.glyphs) {
      const e = editOf(edits, g.show);
      const unit = spaceOf(p, [{ ...l, glyphs: [g] }], c.dir).unit(0);
      e.moves[g.k] = move === null ? null : move / unit;
      e.settled.add(g.k);
    }
  });
  for (const w of c.laid.words)
    for (const g of c.line.letters[w.like]?.glyphs ?? []) putWords(p, c, w, g, edits);
}

/**
 * A blank goes with the letter before it, or the one after where that one is gone; between two gone, it goes too. A
 * letter no changed line holds stays: one show operator may draw the words of two columns.
 */
function blanksMoved(show: Show, e: NonNullable<ReturnType<Edits["get"]>>): ShowEdit {
  const blank = (k: number): boolean => {
    const code = show.glyphs[k]?.code;
    return !e.settled.has(k) && code !== undefined && show.state.font?.char(code)?.trim() === "";
  };
  const near = (k: number, step: 1 | -1): number | null | undefined => {
    let i = k + step;
    while (blank(i)) i += step;
    return e.settled.has(i) ? (e.moves[i] ?? null) : i >= 0 && i < show.glyphs.length ? 0 : undefined;
  };
  const moves = e.moves.map((m, k) => {
    if (!blank(k)) return m;
    const [before, after] = [near(k, -1), near(k, 1)];
    return before ?? after ?? (before === undefined && after === undefined ? 0 : null);
  });
  return { show, moves, puts: e.puts };
}

const changed = (s: ShowEdit): boolean => s.puts.length > 0 || s.moves.some((m) => m === null || Math.abs(m) > 1e-6);

/** The show operators `edits` changes. */
export const changedShows = (edits: Edits): ShowEdit[] => [...edits].map(([show, e]) => blanksMoved(show, e)).filter(changed);

/** The marks round the changed letters of show operators written without the text they say, and all those they hold. */
export function unsaidMarks(
  doc: ObjectDoc,
  p: Pick<Page, "node" | "marks">,
  shows: readonly ShowEdit[],
): { readonly splices: readonly Splice[]; readonly under: ReadonlySet<Show> } {
  const streams = contentStreams(doc, p.node);
  const marks = new Set(shows.flatMap((s) => (s.puts.length > 0 || s.moves.includes(null) ? (p.marks.get(s.show) ?? []) : [])));
  const said = [...marks].flatMap((mark) => {
    const ref = "form" in mark.in ? mark.in.form.ref : streams[mark.in.stream];
    const data = ref === undefined ? null : doc.decoded(ref);
    const splice = data instanceof Uint8Array ? unsaid(doc, mark, data) : null;
    return splice === null ? [] : [{ mark, splice }];
  });
  const under = [...p.marks].flatMap(([show, on]) => (said.some((m) => on.includes(m.mark)) ? [show] : []));
  return { splices: said.map((m) => m.splice), under: new Set(under) };
}
