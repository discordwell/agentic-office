// What a deck does while it is shown and a new slide or a new box does not take part in: slides that go on by themselves
// after some seconds, a custom show that holds every slide, boxes and lines that come one by one on a click. A script
// copies what stands on a slide and not what the show does with it, and nothing on the slide itself tells of it. And a
// new slide that is hidden among shown ones, as the one it was copied from is. Silent for a deck of too few slides to
// have a way of its own, and where a slide or a box had no part in it before.
import { bodyWords, cut, listed, slidesNow, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { packagePart } from "@agentic-office/service/core/opc";
import type { PieceModel, SlideModel } from "@agentic-office/service/core/pml";
import type { DeckLook } from "./parts.ts";
import { slidesOf, type Spot } from "./said-once.ts";

/** Slides, or boxes of a slide, from which on what each of them does is the deck's way. */
const SLIDES = 3;
const BOXES = 2;
/** The share of a slide's pieces that a copy of it has by their names. */
const COPIED = 0.7;
const HEADS: ReadonlySet<string> = new Set(["title", "ctrTitle", "subTitle", "sldNum", "ftr", "dt"]);

const numbered = (read: DeckRead, all: readonly SlideModel[]): Spot[] => all.map((s) => ({ key: String(s.key), slide: read.deck.slides.indexOf(s) + 1 }));
const shown = (all: readonly SlideModel[]): SlideModel[] => all.filter((s) => !s.hidden);
const sourceOf = ({ doc }: DeckRead, { part, from, to }: { readonly part: string; readonly from: number; readonly to: number }): string => (packagePart(doc, part)?.xml?.text ?? "").slice(from, to);

/** After how many milliseconds a slide goes on by itself; null for one that waits. */
function goesOn(read: DeckRead, s: SlideModel): number | null {
  const tag = s.transition === null ? null : /<(?:\w+:)?transition\b[^>]*>/u.exec(sourceOf(read, s.transition.src));
  const after = /\badvTm="(\d+)"/u.exec(tag?.[0] ?? "");
  return after === null ? null : Number(after[1]);
}

function waits(was: DeckRead, now: DeckRead, fresh: readonly SlideModel[], kept: readonly SlideModel[]): Finding[] {
  const times = shown(kept).map((s) => goesOn(now, s));
  const [first] = times;
  if (times.length < SLIDES || first == null || times.includes(null) || shown(was.deck.slides).some((s) => goesOn(was, s) === null)) return [];
  const still = shown(fresh).filter((s) => goesOn(now, s) === null);
  const same = times.every((t) => t === first) ? `, after ${first / 1000} s` : "";
  const [new_, stay, it] = still.length === 1 ? ["this new one", "stays", "it"] : ["these new ones", "stay", "them"];
  return still.length === 0 ? [] : [{
    key: "show waits",
    at: slidesOf(numbered(now, still)),
    seen: `every other slide goes on by itself${same}, and ${new_} ${stay} until somebody clicks`,
    fix: `Give ${it} the time that the others have (<p:transition advClick="0" advTm="${first}"/> right after <p:clrMapOvr>)`,
    rank: 1,
  }];
}

type Show = DeckRead["deck"]["customShows"][number];
const holds = (show: Show, s: SlideModel): boolean => show.entries.some((e) => e.slide === s.key);
function outsideShows(was: DeckRead, now: DeckRead, fresh: readonly SlideModel[], kept: readonly SlideModel[]): Finding[] {
  const all = shown(was.deck.slides);
  const whole = now.deck.customShows.filter((show) => {
    const old = was.deck.customShows.find((x) => x.name === show.name);
    return old !== undefined && all.length >= SLIDES && all.every((s) => holds(old, s)) && shown(kept).every((s) => holds(show, s));
  });
  const out = shown(fresh).filter((s) => whole.length > 0 && whole.every((show) => !holds(show, s)));
  if (out.length === 0) return [];
  const [shows, hold, that] = whole.length === 1 ? ["show", "holds", "that show"] : ["shows", "hold", "those shows"];
  const [new_, it, is] = out.length === 1 ? ["this new one", "it", "it is"] : ["these new ones", "them", "they are"];
  return [{
    key: "show lacks",
    at: slidesOf(numbered(now, out)),
    seen: `the custom ${shows} ${listed(whole.map((x) => `"${cut(x.name)}"`))} ${hold} every other slide and not ${new_}`,
    fix: `Put ${it} into ${that} too, or say in your reply that ${is} not in ${whole.length === 1 ? "it" : "them"}`,
    rank: 1,
  }];
}

/** The pieces of a slide that a show can bring in, without its heads and its foot. */
const bodies = (s: SlideModel): PieceModel[] => s.pieces.filter((p) => !HEADS.has(p.placeholder?.type ?? ""));
const wordsOf = (p: PieceModel): string => bodyWords(p.text).trim();
/** What each paragraph of it says, "" for an empty one. */
const said = ({ text }: PieceModel): string[] => (text === null ? [] : text.paragraphs.map((p) => bodyWords({ ...text, paragraphs: [p] }).trim()));
const lines = (p: PieceModel): number[] => said(p).flatMap((words, k) => (words === "" ? [] : [k]));

/** What of a slide comes in on a click or after another, by the shape's number: its lines, or null for the whole of it. */
function comesIn(read: DeckRead, s: SlideModel): ReadonlyMap<number, ReadonlySet<number> | null> {
  const out = new Map<number, Set<number> | null>();
  for (const { node, targets } of s.timing?.effects ?? []) {
    if (!/\bpresetClass="entr"/u.test(sourceOf(read, node))) continue;
    for (const { spid, paragraphs } of targets) {
      const has = out.get(spid);
      if (paragraphs === null || has === null) out.set(spid, null);
      else out.set(spid, new Set([...(has ?? []), ...Array.from({ length: paragraphs[1] - paragraphs[0] + 1 }, (_, k) => paragraphs[0] + k)]));
    }
  }
  return out;
}

function thereFromTheStart(was: DeckRead, now: DeckRead, o: SlideModel, s: SlideModel): Finding[] {
  const [before, after] = [comesIn(was, o), comesIn(now, s)];
  if (before.size === 0) return [];
  const at = `slide ${now.deck.slides.indexOf(s) + 1}`;
  const olds = bodies(o);
  const isOld = (p: PieceModel): boolean => olds.some((x) => x.fileId === p.fileId || (wordsOf(x) !== "" && wordsOf(x) === wordsOf(p)));
  const boxes = olds.length < BOXES || !olds.every((p) => before.has(p.fileId)) ? [] : bodies(s).filter((p) => !isOld(p) && !after.has(p.fileId));
  const ends = bodies(s).flatMap((p) => {
    const old = olds.find((x) => x.fileId === p.fileId);
    const [had, has] = [before.get(p.fileId), after.get(p.fileId)];
    if (old === undefined || had == null || has == null || lines(old).length < BOXES || !lines(old).every((k) => had.has(k))) return [];
    const still = lines(p).filter((k) => !has.has(k));
    return still.length === 0 ? [] : [{ p, still }];
  });
  return [
    ...boxes.map((p): Finding => ({
      key: `show box ${p.fileId}`,
      at,
      seen: `its other boxes come in one by one, and the new "${cut(wordsOf(p) === "" ? p.name : wordsOf(p))}" stands there from the start`,
      fix: "Let it come in with an effect like theirs, in its turn, or say in your reply that it does not",
      rank: 1,
    })),
    ...ends.map(({ p, still }): Finding => {
      const [first = 0] = still;
      return {
        key: `show line ${p.fileId}`,
        at,
        seen: `the lines of "${cut(p.name)}" come in one by one, and "${cut(said(p)[first] ?? "")}"${still.length === 1 ? "" : ` and ${still.length - 1} more`} ${still.length === 1 ? "stands" : "stand"} there from the start`,
        fix: "Give each line an effect of its own, in its turn, or say in your reply that they do not come in",
        rank: 1,
      };
    }),
  ];
}

/** The hidden slide that a new one was made from, by its layout and the names of what stands on it. */
function hiddenLike(s: SlideModel, all: readonly SlideModel[]): SlideModel | undefined {
  const names = new Set(s.pieces.map((p) => p.name));
  return all.find((x) => x !== s && x.hidden && x.layout === s.layout && x.pieces.length > 1 && x.pieces.filter((p) => names.has(p.name)).length >= Math.max(x.pieces.length, names.size) * COPIED);
}
function hiddenCopies(now: DeckRead, fresh: readonly SlideModel[], kept: readonly SlideModel[]): Finding[] {
  const { slides } = now.deck;
  return fresh.flatMap((s): Finding[] => {
    const k = slides.indexOf(s);
    // One that was put among hidden ones is meant to be so.
    if (!s.hidden || slides[k - 1]?.hidden === true || slides[k + 1]?.hidden === true) return [];
    const like = hiddenLike(s, kept);
    return like === undefined ? [] : [{ key: `show hidden ${s.key}`, at: `slide ${k + 1}`, seen: `this new slide is hidden, as slide ${slides.indexOf(like) + 1} is that it was made from: a show passes over it`, fix: "Show it, unless it is meant to be hidden: then say so in your reply", rank: 1 }];
  });
}

export function apartInShow({ was, now }: Pick<DeckLook, "was" | "now">): Finding[] {
  if (was === null) return [];
  const { to, fresh } = slidesNow(was, now);
  const [news, kept] = [[...fresh], [...to.values()]];
  return [
    ...(news.length === 0 ? [] : [...waits(was, now, news, kept), ...outsideShows(was, now, news, kept), ...hiddenCopies(now, news, kept)]),
    ...[...to].flatMap(([o, s]) => (o.timing === null || s.timing === null ? [] : thereFromTheStart(was, now, o, s))),
  ];
}
