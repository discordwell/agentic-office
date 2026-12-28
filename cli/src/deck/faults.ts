// The faults a reply must answer: each ⚑ overflow, words over or under another piece (the engine's overlap, a drawing's
// ink, a piece in front, a line more), words a viewer cannot read on what is behind them, words or ink past a slide's
// edge, a word its box breaks inside itself, a table past its place, a table or a chart past the slide's edge, an empty placeholder, a placeholder's text set
// under its body's size and a picture on the slide masters that a title's or a body's words run into, by a key that
// stays while the fault does, with its size in inches where it has one.
// ao open keeps the file's own; each save's receipt ends with those new since then that the file still has, on every
// slide, and each it had that is now worse. Every slide is listed, since an earlier save may have left a fault on a
// slide this one did not change.
import { existsSync } from "node:fs";
import { join } from "node:path";
import { z } from "zod";
import { readJson, writeJson, type Paths } from "@agentic-office/host/state";
import { arrowFaults, leftLoose, throughOnce, withJoins } from "./arrow-faults.ts";
import { brokenIn } from "@agentic-office/deck/broken-words";
import { allowanceFrom, fitsOf, PIECE, placesOf, type Place } from "./fit-facts.ts";
import { slideSizeIn, type DeckBase } from "@agentic-office/deck/folder";
import { MASTER_MD } from "@agentic-office/deck/master-text";
import type { OverAtOpen, OversAtOpen } from "@agentic-office/deck/onto-nothing";
import { largestByKey, onePerPair, overlapsIn, pairsIn, reachOf, type Overlap } from "@agentic-office/deck/overlaps";
import { flagFault, flagsOf, noFarther } from "@agentic-office/deck/receipt";
import { withTaller } from "./taller.ts";
import { sizeFact } from "@agentic-office/deck/text-size";
import { lineMoreIn } from "@agentic-office/deck/unsure";
import type { OwnAtOpen } from "@agentic-office/deck/untouched";

/** The files that hold a ⚑: each slide's, by its anchor, and what the masters draw under them, by its own name. */
export const flagFiles = (b: DeckBase): { readonly anchor: string; readonly file: string }[] => [
  ...b.slides,
  { anchor: MASTER_MD, file: MASTER_MD },
];

interface Found extends Overlap {
  /** How far it runs over or past, or the move that clears it; null when its words name none. */
  readonly size: number | null;
}

const OVERFLOW = /^ *⚑ (?:overflows by (\d+\.\d\d) in|may overflow(?: by (\d+\.\d\d) in)?)/u;
const PAST = /(\d+\.\d\d) in past the (?:left|top|right|bottom) edge/gu;
/** Words that run past the foot of the band they are drawn on (drawn.ts). */
const PAST_BAND = /^words run (\d+\.\d\d) in past the foot of the band they are drawn on, /u;
/** A table whose foot runs past its placeholder's or the slide's. */
const PAST_PLACE = /^ *⚑ the table's foot runs (\d+\.\d\d) in past /u;
/** A placeholder that holds nothing, which a viewer sees as a gap or, in an editor, as its prompt. */
const EMPTY = /^ *⚑ empty placeholder\b/u;
/** Words drawn in nearly the colour behind them (behind.ts). */
const UNSEEN = /^ *⚑ a viewer can hardly read these words, /u;

/** A picture on the slide masters past the slide's edge, or a slide's title or body running into it (master-met.ts). */
const ON_MASTER = /^ *⚑ (?:it runs (\d+\.\d\d) in past the slide's|the words of .+ run into it: )/u;

/** A table or a chart whose own box runs past the slide's edge, which cuts figures off; a picture or a shape may be meant to. */
const PAST_SLIDE = /^ *⚑ (\d+\.\d\d) in past the slide's (?:left|top|right|bottom) edge/u;
const OF_FIGURES = /^\{[a-z0-9]+\} (?:table|chart)\b/u;

/** A piece line's words or ink drawn past an edge (drawn.ts): of a picture with its ink named, the ink's alone. */
function pastOf(
  line: string,
): { readonly kind: string; readonly text: string; readonly by: number }[] {
  // A piece's own words follow its facts after ": ", which no fact holds.
  const facts = (line.split(": ")[0] ?? "").split(" · ");
  return facts.flatMap((f) => {
    if (!f.startsWith("words drawn at ") && !f.startsWith("drawn ")) return [];
    const ink = f.split("; its ink at ")[1];
    const by = [...(ink ?? f).matchAll(PAST)].map((m) => Number(m[1]));
    if (by.length === 0) return [];
    return [{ kind: f.startsWith("words") ? "words" : "ink", text: f, by: Math.max(...by) }];
  });
}

/** A body's text set by hand under its body's size, as ao/deck runs.ts names it on the piece's line. */
const UNDER =
  /^(\d+(?:\.\d+)?) pt under its placeholder's (\d+(?:\.\d+)?) pt(?:, (its last (?:\d+ paragraphs|paragraph) on another slide) keeps? that size|, (at which its words fit))?$/u;

/**
 * The size a piece line's fact says its body text is set at by hand, under its body's, with its last paragraphs that
 * another slide takes at its body's size, or whether its words fit at that size; null when none is.
 */
function underBody(line: string): {
  readonly set: number;
  readonly body: number;
  readonly move: string | null;
  readonly fits: boolean;
  /** The text size its line shows. */
  readonly shown: string;
} | null {
  const facts = (line.split(": ")[0] ?? "").split(" · ");
  const m = facts.map((f) => UNDER.exec(f)).find((x) => x !== null);
  if (m === undefined || m === null) return null;
  const [set, body] = [Number(m[1]), Number(m[2])];
  return { set, body, move: m[3] ?? null, fits: m[4] !== undefined, shown: sizeFact(facts) ?? `text ${set} pt` };
}

/** What a body's text set under its body's size answers to: deleting its size where its words fit, else its last ones on another slide. */
function underText(u: NonNullable<ReturnType<typeof underBody>>): string {
  const sizes = `text ${u.set} pt, under the ${u.body} pt of its placeholder's body`;
  if (u.fits) return `${sizes}, at which its words fit: delete \`${u.shown}\` from its line`;
  return `${sizes}: ${u.move === null ? "a larger box, or part of its words on another slide," : u.move} ${/ paragraph on /u.test(u.move ?? "") ? "keeps" : "keep"} that size`;
}

/**
 * A slide file's ⚑ overflows and empty placeholders, its pieces' words or ink past an edge, and a placeholder whose body
 * text is set by hand under its body's size: fewer words keep that size, as they keep words in their box (a table's
 * text has a class of its own, not a body's).
 */
function ownOf(text: string): Found[] {
  const out: Found[] = [];
  let piece: { readonly head: string; readonly anchor: string } | null = null;
  for (const [i, l] of text.split("\n").entries()) {
    const m = PIECE.exec(l);
    if (m !== null) {
      piece = { head: m[1] ?? "", anchor: m[2] ?? "" };
      for (const f of pastOf(l))
        out.push({
          piece: piece.head,
          key: `${piece.anchor}>${f.kind} past an edge`,
          text: f.text,
          line: i + 1,
          size: f.by,
        });
      const band = (l.split(": ")[0] ?? "").split(" · ").find((f) => PAST_BAND.test(f));
      if (band !== undefined)
        out.push({
          piece: piece.head,
          key: `${piece.anchor}>past its band`,
          text: band,
          line: i + 1,
          size: Number(PAST_BAND.exec(band)?.[1]),
        });
      const small = underBody(l);
      if (small !== null)
        out.push({
          piece: piece.head,
          key: `${piece.anchor}>text under its body size`,
          text: underText(small),
          line: i + 1,
          size: null,
        });
      continue;
    }
    if (UNSEEN.test(l) && piece !== null)
      out.push({
        piece: piece.head,
        key: `${piece.anchor}>words unseen`,
        text: l.trim(),
        line: i + 1,
        size: null,
      });
    const master = ON_MASTER.exec(l);
    if (master !== null && piece !== null)
      out.push({
        piece: piece.head,
        key: `${piece.anchor}>${master[1] === undefined ? "under words" : "past the slide"}`,
        text: l.trim(),
        line: i + 1,
        size: master[1] === undefined ? null : Number(master[1]),
      });
    const off = piece !== null && OF_FIGURES.test(piece.head) ? PAST_SLIDE.exec(l) : null;
    if (off !== null && piece !== null)
      out.push({ piece: piece.head, key: `${piece.anchor}>off an edge`, text: l.trim(), line: i + 1, size: Number(off[1]) });
    if (EMPTY.test(l) && piece !== null)
      out.push({
        piece: piece.head,
        key: `${piece.anchor}>empty placeholder`,
        text: l.trim(),
        line: i + 1,
        size: null,
      });
    const broken = brokenIn(l);
    if (broken !== null && piece !== null)
      out.push({ piece: piece.head, key: `${piece.anchor}>breaks ${broken}`, text: l.trim(), line: i + 1, size: null });
    const placed = PAST_PLACE.exec(l);
    if (placed !== null && piece !== null)
      out.push({
        piece: piece.head,
        key: `${piece.anchor}>past its place`,
        text: l.trim(),
        line: i + 1,
        size: Number(placed[1]),
      });
    const o = OVERFLOW.exec(l);
    if (o === null || piece === null) continue;
    const sure = o[1] !== undefined;
    out.push({
      piece: piece.head,
      key: `${piece.anchor}>${sure ? "overflows" : "may overflow"}`,
      text: l.trim(),
      line: i + 1,
      size: Number(o[1] ?? o[2] ?? 0),
    });
  }
  return out;
}

/** Every fault a slide file shows. */
const faultsIn = (text: string): Found[] => [
  ...ownOf(text),
  ...arrowFaults(text),
  ...[...overlapsIn(text), ...lineMoreIn(text)].map(({ reach, ...f }) => ({ ...f, size: reach === undefined ? reachOf(f.text) : reach })),
];

/** Each fault of a laid-out deck, by key, with its size. */
const sizesOf = (b: DeckBase): Map<string, number | null> =>
  largestByKey(flagFiles(b).flatMap((s) => faultsIn(b.files[s.file] ?? "")));

const Sized = z.array(z.tuple([z.string(), z.nullable(z.number())]));
const OpenedSchema = z.strictObject({
  schema: z.literal(1),
  faults: Sized,
  /** Each ⚑ by its slide's anchor and its kind on its piece (flagFault), with the inches it names. */
  flags: z.optional(Sized),
  /** Each piece's fitsOf. */
  fits: z.optional(z.array(z.tuple([z.string(), z.string()]))),
  /** Each piece's place, x and y in inches. */
  places: z.optional(z.array(z.tuple([z.string(), z.tuple([z.number(), z.number()])]))),
  /** How far past its box each piece's words ran, in EMU (onto-nothing.ts): onto nothing with no ⚑, or with one. */
  quiet: z.optional(z.array(z.tuple([z.string(), z.number()]))),
  flagged: z.optional(z.array(z.tuple([z.string(), z.number()]))),
  /** What the file held of each piece (untouched.ts). */
  signs: z.optional(z.array(z.tuple([z.string(), z.string()]))),
  /** The looks many of its pieces had, by their keys (uneven.ts). */
  habits: z.optional(z.array(z.string())),
  faint: z.optional(z.array(z.string())),
  /** The pieces that had an overflow's ⚑ after the last save, for an open after a close to go on from (kept-undo.ts). */
  over: z.optional(z.array(z.string())),
  /** What each connector joins and which words stand beside one, as last shown whole (arrow-faults.ts). */
  joins: z.optional(z.array(z.tuple([z.string(), z.string()]))),
  beside: z.optional(z.array(z.tuple([z.string(), z.string()]))),
});
const openedPath = (p: Paths): string => join(p.state, "deck-opened.json");

/** The pieces a laid-out deck's files have an overflow's ⚑ on, by their anchors; none of no deck. */
export const overflowing = (b: DeckBase | null): ReadonlySet<string> =>
  new Set(
    (b?.slides ?? []).flatMap((s) =>
      ownOf(b?.files[s.file] ?? "").flatMap((f) => /^(.+)>(?:overflows|may overflow)$/u.exec(f.key)?.[1] ?? []),
    ),
  );

/** The same as the last save of the work left them, where its folder is gone and the open goes on from it. */
export const overflowingLeft = (p: Paths): ReadonlySet<string> =>
  new Set(readJson(openedPath(p), OpenedSchema)?.over ?? []);

/**
 * The faults and ⚑ of the deck as ao open laid it out, kept until the folder is closed: the first open's stay, but words
 * a later open finds past their box onto nothing, with no ⚑ of a save's, are the deck's own from then on.
 */
export function keepOpened(
  p: Paths,
  b: DeckBase,
  overs: OversAtOpen = new Map(),
  own: OwnAtOpen = { signs: new Map(), habits: new Set(), faint: null },
): void {
  const ran = (quiet: boolean) => [...overs].flatMap(([a, o]) => (o.quiet === quiet ? [[a, o.by] as const] : []));
  const texts = b.slides.map((s) => b.files[s.file] ?? "");
  if (existsSync(openedPath(p))) {
    const kept = readJson(openedPath(p), OpenedSchema);
    const had = new Map(kept?.quiet ?? []);
    const more = ran(true).filter(([a, by]) => by > (had.get(a) ?? -1));
    const joins = withJoins(kept, texts);
    if (kept === null || (more.length === 0 && joins === null)) return;
    writeJson(openedPath(p), { ...kept, ...joins, quiet: [...new Map([...had, ...more])] });
    return;
  }
  const flags = largestByKey(
    flagFiles(b).flatMap((s) =>
      [...flagsOf(b.files[s.file] ?? "").keys(), ...(b.quiet[s.anchor] ?? [])].map((k) => {
        const f = flagFault(k);
        return { key: `${s.anchor} ${f.kind}`, size: f.by };
      }),
    ),
  );
  const fits = b.slides.flatMap((s) => [...fitsOf(b.files[s.file] ?? "")]);
  const places = b.slides.flatMap((s) =>
    [...placesOf(b.files[s.file] ?? "")].map(([a, at]) => [a, [at.x, at.y]] as const),
  );
  const record = {
    schema: 1,
    faults: [...sizesOf(b)],
    flags: [...flags],
    fits,
    places,
    quiet: ran(true),
    flagged: ran(false),
    signs: [...own.signs],
    habits: [...own.habits],
    ...(own.faint === null ? {} : { faint: [...own.faint] }),
    ...withJoins(null, texts),
  };
  writeJson(openedPath(p), record);
}

/** Adds the looks of another deck's faint words (faintPairs) to the deck's own, which one made in its look has. */
export function alsoFaint(p: Paths, looks: readonly string[]): void {
  const kept = readJson(openedPath(p), OpenedSchema);
  if (kept !== null && looks.length > 0) writeJson(openedPath(p), { ...kept, faint: [...new Set([...(kept.faint ?? []), ...looks])] });
}

/** What ao open kept, with each anchor in it written as the one `to` gives for it (opened-again.ts). */
export function reanchorOpened(p: Paths, to: ReadonlyMap<string, string>): void {
  const kept = readJson(openedPath(p), OpenedSchema);
  if (kept === null) return;
  const text = JSON.stringify(kept).replace(/[a-z0-9]+/gu, (w) => to.get(w) ?? w);
  writeJson(openedPath(p), JSON.parse(text));
}

/** How far past its box each piece's words ran at ao open, by its anchor; none where no open kept it. */
export function oversAtOpen(p: Paths): OversAtOpen {
  const o = readJson(openedPath(p), OpenedSchema);
  return new Map<string, OverAtOpen>([
    ...(o?.flagged ?? []).map(([a, by]) => [a, { by, quiet: false }] as const),
    ...(o?.quiet ?? []).map(([a, by]) => [a, { by, quiet: true }] as const),
  ]);
}

/** What was the deck's own at ao open; null where no open kept it yet, so its deck is all its own. */
export function ownAtOpen(p: Paths): OwnAtOpen | null {
  const o = readJson(openedPath(p), OpenedSchema);
  if (o === null) return null;
  const faint = o.faint === undefined ? null : new Set(o.faint);
  return { signs: new Map(o.signs ?? []), habits: new Set(o.habits ?? []), faint };
}

/** Whether an overflow keyed by its piece's anchor is one ao open's deck had: the piece's words and box as then. */
const overflowAtOpen = (fits: ReadonlyMap<string, string>, anchor: string, now: string): boolean =>
  fits.has(anchor) && fits.get(anchor) === fitsOf(now).get(anchor);

/**
 * Whether a ⚑ line of a slide's file now (keyed as flagsOf keys it) is one the deck had at ao open: on that piece, of
 * that kind and as far or less, or an overflow of a piece whose words and box are as they were then.
 */
export function heldAtOpen(p: Paths): (slide: string, key: string, now: string) => boolean {
  const o = readJson(openedPath(p), OpenedSchema);
  const flags = new Map(o?.flags ?? []);
  const fits = new Map(o?.fits ?? []);
  return (slide, key, now) => {
    const f = flagFault(key);
    const was = flags.get(`${slide} ${f.kind}`);
    if (was !== undefined && noFarther(was, f.by)) return true;
    const anchor = /^\{([a-z0-9]+)\} /u.exec(key)?.[1];
    const flag = key.slice(Math.max(0, key.indexOf("⚑")));
    return anchor !== undefined && OVERFLOW.test(flag) && overflowAtOpen(fits, anchor, now);
  };
}

/**
 * The mark of a fault the file had at open: how much worse it is now, or null when it is not. `allow`: the most it can
 * have grown by (allowanceFrom), null for no bound.
 */
function worse(was: number | null, now: number | null, allow: number | null): string | null {
  if (was === null || now === null) return null;
  const by = allow === null ? now - was : Math.min(now - was, allow);
  return by < 0.01 ? null : ` (${by.toFixed(2)} in worse than at ao open)`;
}

/** A fault of the deck as it is laid out now that is new since ao open, or worse: `mark` says by how much, else "". */
export interface Standing extends Found {
  /** The slide's anchor, or the masters' file. */
  readonly anchor: string;
  readonly file: string;
  readonly mark: string;
  /** Its ⚑ as the slide's file has it, where `text` may offer more. */
  readonly flag: string;
}

/** A deck's places left empty at ao open, for others to fill: one like them on a slide copied since is no fault either. */
function leftToFill(had: ReadonlyMap<string, unknown>, places: ReadonlyMap<string, Place>): (key: string, at: ReadonlyMap<string, Place>) => boolean {
  const placeOf = (key: string, at: ReadonlyMap<string, Place>): string => (key.endsWith(">empty placeholder") ? JSON.stringify(at.get(key.split(">")[0] ?? "")) : "");
  const left = new Set([...had.keys()].map((key) => placeOf(key, places)).filter((x) => x !== ""));
  return (key, at) => left.has(placeOf(key, at));
}

/**
 * Those faults, on every slide, two pieces on one another once. `before`: the base the save started from, which stands
 * for the open in a folder whose state holds no open's faults.
 */
export function standingIn(p: Paths, before: DeckBase, now: DeckBase): Standing[] {
  keepOpened(p, before);
  const opened = readJson(openedPath(p), OpenedSchema);
  if (opened !== null) writeJson(openedPath(p), { ...opened, over: [...overflowing(now)] });
  const had = new Map(opened?.faults ?? []);
  const fits = new Map(opened?.fits ?? []);
  const places = new Map((opened?.places ?? []).map(([a, [x, y]]) => [a, { x, y }] as const));
  const [stood, isLeft] = [pairsIn(had.keys()), leftToFill(had, places)];
  const height = slideSizeIn(now.files["deck.md"])?.h ?? null;
  return flagFiles(now).flatMap((s) => {
    const text = now.files[s.file] ?? "";
    const [allow, at] = [allowanceFrom(fits, places, text), placesOf(text)];
    const loose = leftLoose(text, opened).map((f) => ({ ...f, anchor: s.anchor, file: s.file, mark: "", flag: f.text }));
    const own = faultsIn(text).flatMap((f) => {
      const [anchor = "", kind] = f.key.split(">");
      const kept = (kind === "overflows" || kind === "may overflow") && overflowAtOpen(fits, anchor, text);
      const was = had.has(f.key) ? (had.get(f.key) ?? null) : kept || stood(f.key) || isLeft(f.key, at) ? f.size : undefined;
      const mark = was === undefined ? "" : worse(was, f.size, allow(f.key, f.text));
      return mark === null ? [] : [{ ...f, text: withTaller(f.text, anchor, text, height), anchor: s.anchor, file: s.file, mark, flag: f.text }];
    });
    return throughOnce([...onePerPair(own), ...loose]);
  });
}
