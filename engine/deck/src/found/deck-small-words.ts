// A table, or a slide's running text, set much smaller than the deck sets the same elsewhere, with empty room under it
// that would hold it larger: the size that fits is found by laying the slide out again. Only what a change wrote is
// looked at: a table or a text that the old deck had, in that size, is its way.
import { slidesNow, bodyWords, isNoteText, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { brokenWord, fitSlide, packMetrics, type SlideFit } from "@agentic-office/service/core/fit";
import { comeByClicks, effectiveRun, type DeckModel, type PieceModel, type SlideModel, type TextBody } from "@agentic-office/service/core/pml";
import { plainText } from "@agentic-office/service/core/pieces";
import { slideFit, type Placed } from "../drawn.ts";
import { once, quoted } from "@agentic-office/service/ao/found";
import { type DeckLook } from "@agentic-office/service/ao/found";

/** Words this size or larger are read from any seat; a table in them is small only beside tables that all have one size. */
const LARGE = 14;
/** The size is well under the others' where it is at most this share of theirs. */
const SHARE = 0.8;
/** The same elsewhere: on this many slides at least. */
const OTHERS = 2;
/** The share of the slide's height that stands empty under it at least. */
const EMPTY = 0.12;
/** A note under it, which moves down with its foot, is at most this high, 0.6 in. */
const NOTE = 548_640;
/** Kept free over what stands under it or over the slide's foot, 0.1 in; and the foot of a slide with nothing there. */
const GAP = 91_440;
const FOOT = 0.9;
/** A text that runs on, and no label or source: its words, and the share of the slide's width it takes. */
const RUNNING = 20;
const WIDE = 0.35;
/** A deck's own small print, whose size a new note takes, has this many words at least: a label has fewer. */
const NOTES = 8;

const FEET: ReadonlySet<string> = new Set(["dt", "ftr", "sldNum"]);

interface Sized {
  readonly kind: "table" | "text";
  readonly slide: number;
  readonly at: number;
  readonly words: string;
  /** The size most of its letters have, in points. */
  readonly size: number;
}

const bodiesOf = (p: PieceModel): { readonly body: TextBody; readonly cell?: readonly [number, number] }[] =>
  p.table !== null ? p.table.rows.flatMap((r, i) => r.cells.map((c, j) => ({ body: c.text, cell: [i, j] as const }))) : p.text === null ? [] : [{ body: p.text }];

/** The size most of the letters of a piece have, in points, before any shrink; null for a piece without words. */
export function sizeOf(deck: DeckModel, s: SlideModel, path: readonly number[], p: PieceModel): number | null {
  const letters = new Map<number, number>();
  for (const { body, cell } of bodiesOf(p))
    body.paragraphs.forEach((para, n) =>
      para.runs.forEach((r, j) => {
        if (r.kind !== "text" || r.text.trim() === "") return;
        const { sizePt } = effectiveRun(deck, s, { piece: path, ...(cell === undefined ? {} : { cell }) }, n, j);
        letters.set(sizePt, (letters.get(sizePt) ?? 0) + r.text.length);
      }),
    );
  return [...letters].toSorted((a, b) => b[1] - a[1])[0]?.[0] ?? null;
}

/** Whether a text stands on a card, its own or one under it: the card's size sets its own. */
const carded = (all: readonly Placed[], at: number, p: PieceModel): boolean =>
  (p.fill !== "none" && p.fill !== "inherited") ||
  (p.style?.fill ?? null) !== null ||
  all.slice(0, at).some(([q, , e]) => e?.opaque === true && q.box.x <= p.box.x && q.box.y <= p.box.y && q.box.x + q.box.w >= p.box.x + p.box.w && q.box.y + q.box.h >= p.box.y + p.box.h);

/** What a slide shows and a note under it speaks of. */
const SHOWN: ReadonlySet<string> = new Set(["table", "chart", "picture"]);

/** Whether a text is no higher than a note and stands close under a table, a chart or a picture, over half its width at least. */
const isUnderShown = (all: readonly Placed[], at: number): boolean => {
  const own = all[at]?.[2]?.text ?? null;
  return (
    own !== null &&
    own.h <= NOTE &&
    all.some(([q, , e]) => SHOWN.has(q.kind) && !q.hidden && own.y >= footOf(e) - GAP && own.y - footOf(e) <= NOTE && Math.min(own.x + own.w, q.box.x + q.box.w) - Math.max(own.x, q.box.x) >= own.w / 2)
  );
};

/** Whether a piece is a text that runs on across the slide, and no title, label, source, note or card. */
function isRunning(deck: DeckModel, all: readonly Placed[], at: number): boolean {
  const [p, path] = all[at] ?? [];
  if (p === undefined || path === undefined || p.text === null || p.hidden || path.length > 1) return false;
  const type = p.placeholder?.type ?? "";
  if (/title/iu.test(type) || FEET.has(type) || p.text.bodyPr.autofit?.kind === "shrink" || p.box.w < deck.size.cx * WIDE) return false;
  const words = bodyWords(p.text);
  return words.split(" ").length >= RUNNING && !isNoteText(words) && !isUnderShown(all, at) && !carded(all, at, p);
}

/** The smallest size the deck has a note in, or any text of its own that is no label, a placeholder's or a card's. */
const smallPrint = (deck: DeckModel): number =>
  Math.min(...deck.slides.flatMap((s, i) => {
    const all = slideFit(deck, i)?.all ?? [];
    return all.flatMap(([p, path], at) =>
      p.text === null || p.hidden || p.placeholder !== null || bodyWords(p.text).split(" ").length < NOTES || carded(all, at, p) ? [] : [sizeOf(deck, s, path, p) ?? Infinity],
    );
  }));

/** A slide's tables, and the widest of its running texts, each with its size. */
function sizedOn(deck: DeckModel, s: SlideModel, i: number): Sized[] {
  const all = slideFit(deck, i)?.all ?? [];
  const sized = (kind: Sized["kind"], at: number, words: string): Sized[] => {
    const [p, path] = all[at] ?? [];
    const size = p === undefined || path === undefined ? null : sizeOf(deck, s, path, p);
    return size === null ? [] : [{ kind, slide: i, at, words, size }];
  };
  const widest = all.flatMap(([p], at) => (isRunning(deck, all, at) ? [{ at, words: bodyWords(p.text), w: p.box.w }] : [])).toSorted((a, b) => b.w - a.w)[0];
  return [
    ...all.flatMap(([p], at) => (p.table === null || p.hidden ? [] : sized("table", at, p.table.rows[0]?.cells.map((c) => bodyWords(c.text)).filter((w) => w !== "").join(" | ") ?? ""))),
    ...(widest === undefined ? [] : sized("text", widest.at, widest.words)),
  ];
}

const larger = (b: TextBody, pt: number): TextBody => ({
  ...b,
  paragraphs: b.paragraphs.map((p) => ({ ...p, end: p.end === null ? null : { ...p.end, size: pt * 100 }, runs: p.runs.map((r) => (r.kind === "math" ? r : { ...r, props: { ...r.props, size: pt * 100 } })) })),
});

/** The piece at `path` of these with all its words in one size. */
function resized(pieces: readonly PieceModel[], [i = 0, ...rest]: readonly number[], pt: number): PieceModel[] {
  return pieces.map((p, k): PieceModel => {
    if (k !== i) return p;
    if (rest.length > 0) return { ...p, children: resized(p.children, rest, pt) };
    const table = p.table === null ? null : { ...p.table, rows: p.table.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, text: larger(c.text, pt) })) })) };
    return { ...p, table, text: p.text === null ? null : larger(p.text, pt) };
  });
}

const breaks = (p: PieceModel, path: readonly number[], fit: SlideFit): boolean =>
  fit.bodies.some((b) => {
    if (b.path.join() !== path.join()) return false;
    const body = b.cell === undefined ? p.text : p.table?.rows[b.cell[0]]?.cells[b.cell[1]]?.text;
    return body?.paragraphs.some((para, i) => brokenWord(plainText(para), b.layout.counts[i] ?? []) !== null) === true;
  });

const footOf = (e: Placed[2]): number => (e === undefined ? 0 : Math.max(e.box.y + e.box.h * Number(e.text === null || e.content), e.text === null ? 0 : e.text.y + e.text.h));

interface Room {
  /** Where the piece has to end. */
  readonly ends: number;
  /** The top of the box of the note that stands under it and goes down with its foot; null for none. */
  readonly note: number | null;
}

/** The room under a piece: to the next one, or to the slide's foot, less a note that stands between. */
function roomUnder(deck: DeckModel, all: readonly Placed[], at: number): Room {
  const own = all[at]?.[2]?.box;
  const foot = footOf(all[at]?.[2]);
  if (own === undefined) return { ends: 0, note: null };
  const under = all.flatMap(([p, path, e], k) => {
    const ink = e?.text ?? e?.ink ?? null;
    if (k === at || p.kind === "group" || p.hidden || ink === null || ink.y < own.y + GAP) return [];
    const feet = FEET.has(p.placeholder?.type ?? "");
    if ((ink.x >= own.x + own.w || ink.x + ink.w <= own.x) && !feet) return [];
    return [{ top: ink.y, end: ink.y + ink.h, box: p.box.y, note: !feet && path.length === 1 && p.kind === "text" && e?.opaque === false && ink.h <= NOTE && ink.y >= foot }];
  });
  const end = Math.min(deck.size.cy * FOOT, ...under.filter((u) => !u.note).map((u) => u.top)) - GAP;
  const notes = under.filter((u) => u.note && u.top < end);
  if (notes.length === 0) return { ends: end, note: null };
  return { ends: end - (Math.max(...notes.map((u) => u.end)) - foot), note: Math.min(...notes.map((u) => u.box)) };
}

interface Fits {
  readonly pt: number;
  readonly foot: number;
}

/** The largest size up to `most` in which the piece keeps to the room under it, with its words whole. */
function sizeThatFits(deck: DeckModel, s: SlideModel, [p, path]: Placed, size: number, most: number, ends: number): Fits | null {
  for (let pt = most; pt * SHARE >= size; pt--) {
    const slide: SlideModel = { ...s, pieces: resized(s.pieces, path, pt) };
    const fit = fitSlide(deck, slide, packMetrics());
    const e = path.slice(1).reduce((x, k) => x?.members.find((m) => m.path.at(-1) === k), fit.pieces.find((x) => x.path[0] === path[0]));
    if (e !== undefined && footOf(e) <= ends && !breaks(p, path, fit)) return { pt, foot: footOf(e) };
  }
  return null;
}

const middle = (xs: readonly number[]): number => xs.toSorted((a, b) => a - b)[Math.floor(xs.length / 2)] ?? 0;

/** The pieces the change left as they were, or in the size the slide had the like in before, and texts as small as the old deck's own notes. */
function stood(was: DeckRead | null, now: DeckRead): (x: Sized) => boolean {
  if (was === null) return () => false;
  const olds = was.deck.slides.flatMap((s, i) => sizedOn(was.deck, s, i));
  const from = new Map([...slidesNow(was, now).to].map(([o, n]) => [now.deck.slides.indexOf(n), was.deck.slides.indexOf(o)]));
  const print = smallPrint(was.deck);
  return (x) => (x.kind === "text" && x.size >= print) || olds.some((o) => o.kind === x.kind && o.size <= x.size && (o.words === x.words || o.slide === from.get(x.slide)));
}

const range = (xs: readonly number[]): string => (Math.min(...xs) === Math.max(...xs) ? `${xs[0] ?? 0}` : `${Math.min(...xs)} to ${Math.max(...xs)}`);

/** What to say of a piece that would fit larger, and how; null where there is little room, or a click changes the slide. */
function roomier({ doc, deck }: DeckRead, x: Sized, usual: number): { readonly free: string; readonly fix: string } | null {
  const [s, all] = [deck.slides[x.slide], slideFit(deck, x.slide)?.all ?? []];
  const placed = all[x.at];
  if (s === undefined || placed === undefined || comeByClicks(doc, s)) return null;
  const { ends, note } = roomUnder(deck, all, x.at);
  const foot = footOf(placed[2]);
  const fits = ends - foot < deck.size.cy * EMPTY ? null : sizeThatFits(deck, s, placed, x.size, usual, ends);
  if (fits === null) return null;
  const moved = note === null ? "" : ` and move what stands under it down to y ${((note + fits.foot - foot) / 914_400).toFixed(2)} in`;
  return { free: ((ends - foot) / 914_400).toFixed(1), fix: `Set its words at ${fits.pt} pt${moved}, which fits there` };
}

export function smallWords({ was, now }: DeckLook): Finding[] {
  // A text small from the start, as a slide of small print, is meant; one that a change made small beside the rest is not.
  const all = now.deck.slides.flatMap((s, i) => (s.hidden ? [] : sizedOn(now.deck, s, i))).filter((x) => x.kind === "table" || was !== null);
  const old = once(() => stood(was, now));
  const small = all.flatMap((x) => {
    const same = all.filter((o) => o.kind === x.kind && o.slide !== x.slide);
    // Two that one change made small are no measure for each other.
    const others = same.some((o) => o.size <= x.size) && was !== null ? same.filter((o) => o.size > x.size || old()(o)) : same;
    const sizes = others.map((o) => o.size);
    const usual = middle(sizes);
    const alike = x.kind === "table" && was !== null && new Set(sizes).size === 1;
    const under = (x.size < LARGE || alike) && x.size <= usual * SHARE && Math.min(...sizes) > x.size;
    return under && new Set(others.map((o) => o.slide)).size >= OTHERS ? [{ x, sizes, usual, which: others.length < same.length ? "own" : "other" }] : [];
  });
  return small.flatMap(({ x, sizes, usual, which }): Finding[] => {
    const room = old()(x) ? null : roomier(now, x, usual);
    if (room === null) return [];
    return [
      {
        ...{ key: `small ${x.words}`, at: `slide ${x.slide + 1}`, rank: 2 },
        seen: `the ${x.kind} ${quoted(x.words)} is in ${x.size} pt, where the deck's ${which} ${x.kind}s have ${range(sizes)} pt, and ${room.free} in under it ${room.free === "1.0" ? "stands" : "stand"} empty`,
        fix: room.fix,
      },
    ];
  });
}
