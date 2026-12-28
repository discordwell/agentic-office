// Two text bodies compared: their paragraphs paired, the words of each pair by the engine's word diff, and the looks of
// the words both keep. A paragraph's words are one string, a break and a field in it one sign or name each, with the
// place where each of its runs begins, so that a place in the words finds its run.
import type { PartName } from "@agentic-office/types";
import { align, bagOf, increasing, similarity, type Item } from "../compare/align.ts";
import { wordRegions, type Region } from "../ops/diff.ts";
import { fieldAtom, plainText } from "../pieces/text.ts";
import { pieceAt, type ParagraphModel, type RunModel, type SlideModel, type TextAt, type TextBody } from "../pml/index.ts";
import { A, kid } from "../pml/xml.ts";
import type { Ctx, PropDiff, Properties, SideCtx } from "./ctx.ts";
import { whichOf, type Said } from "./news.ts";
import { paraSeen, runSeen, type Seen } from "./seen.ts";
import { PARA, RUN } from "./stated.ts";
import { canon } from "./canon.ts";
import { cutsBetween, type Cut } from "./cuts.ts";

/** A text body in one deck; `slide` null for one of a master or layout, whose looks nothing here resolves. */
export interface BodyAt {
  readonly side: SideCtx;
  readonly part: PartName;
  readonly slide: SlideModel | null;
  readonly at: TextAt;
  readonly body: TextBody;
}

/** Words that both keep, by their places in each paragraph, with a property that does not look the same on them. */
export interface LookDiff extends PropDiff {
  readonly from: number;
  readonly to: number;
  readonly fromB: number;
}

export interface ParaPair {
  readonly a: number;
  readonly b: number;
  /** It stands elsewhere among the paragraphs both have. */
  readonly moved: boolean;
  /** What of its words in `a` gives way to which in `b`. */
  readonly regions: readonly Region[];
  readonly looks: readonly LookDiff[];
  readonly props: readonly PropDiff[];
}

export interface BodyDiff {
  readonly pairs: readonly ParaPair[];
  readonly gone: readonly number[];
  readonly added: readonly number[];
  /** Lines cut in two, or made one of two: the first piece is paired with the whole, the others came or went. */
  readonly cuts: readonly Cut[];
}

const runText = (r: RunModel): string =>
  r.kind === "text" ? r.text : r.kind === "field" ? fieldAtom(r.type) : r.kind === "break" ? "↵" : "⟦math⟧";

/** What stands in a row of several paragraphs for the end of each but the last. */
const END = "\n";
/** Paragraphs of a body as one row of words. */
export interface Row {
  readonly of: BodyAt;
  readonly paras: readonly number[];
  /** Their runs, each by its paragraph and its place there; `run` null for a paragraph's end. */
  readonly runs: readonly { readonly run: RunModel | null; readonly para: number; readonly at: number }[];
  readonly text: string;
  /** Where each run begins in the text, and past the last one where it ends. */
  readonly starts: readonly number[];
}
export function rowOf(of: BodyAt, paras: readonly number[]): Row {
  const runs = paras.flatMap((para, k) => {
    const own = of.body.paragraphs[para]?.runs ?? [];
    return [...own.map((run, at) => ({ run, para, at })), ...(k < paras.length - 1 ? [{ run: null, para, at: own.length }] : [])];
  });
  const [starts, texts] = [[0], runs.map(({ run }) => (run === null ? END : runText(run)))];
  for (const text of texts) starts.push((starts.at(-1) ?? 0) + text.length);
  return { of, paras, runs, text: texts.join(""), starts };
}
/** The run that a place in the row's text is in. */
export const runAt = ({ starts }: Row, at: number): number => Math.max(0, starts.findLastIndex((s, i) => s <= at && i < starts.length - 1));

const item = (p: ParagraphModel, index: number): Item => {
  const text = plainText(p);
  return { index, anchor: null, cls: "text", nested: false, text, key: text, row: -1, column: -1 };
};

/** The paragraphs of two bodies that are one, those that stay in order first, then those that went elsewhere. */
export function pairParagraphs(a: TextBody, b: TextBody, news: Said | null): { readonly pairs: Map<number, number>; readonly cuts: readonly Cut[] } {
  const [olds, all] = [a.paragraphs.map(item), b.paragraphs.map(item)];
  const cuts = cutsBetween(olds.map((x) => x.text), all.map((y) => y.text), news?.cuts, new Map([...(news?.was ?? [])].map(([is, was]) => [was, is] as const)));
  const known = new Map(cuts.map((c) => [c.a[0] ?? 0, c.b[0] ?? 0] as const));
  /** The other pieces, which are no line of the other version. */
  const [apartA, apartB] = [new Set(cuts.flatMap((c) => c.a.slice(1))), new Set(cuts.flatMap((c) => c.b.slice(1)))];
  const isOld = (text: string): boolean => olds.some((x) => x.text === text);
  // What the other version made of a line, which it may be here too, and what it put in, which is no line of before.
  for (const y of news === null ? [] : all) {
    const was = isOld(y.text) ? undefined : news?.was.get(y.text);
    const isFree = !apartB.has(y.index) && ![...known.values()].includes(y.index);
    const x = was === undefined || !isFree ? undefined : olds.find((o) => o.text === was && !known.has(o.index) && !apartA.has(o.index) && !all.some((q) => q.text === was));
    if (x !== undefined) known.set(x.index, y.index);
  }
  const [xs, ys] = [olds.filter((x) => !known.has(x.index) && !apartA.has(x.index)), all.filter((y) => ![...known.values()].includes(y.index) && !apartB.has(y.index) && (news?.added.has(y.text) !== true || isOld(y.text)))];
  // The alignment counts by the places in the lists it is given.
  const counted = (list: readonly Item[]): Item[] => list.map((x, k) => ({ ...x, index: k }));
  const pairs = new Map([...known, ...[...align(counted(xs), counted(ys), false)].map(([i, j]) => [xs[i]?.index ?? i, ys[j]?.index ?? j] as const)]);
  // A line is the one with its own words further on, and not the one that says something else in its place.
  const cut = new Set(cuts.map((c) => c.a[0]));
  const goneThere = new Set([...(news?.gone ?? [])].map((x) => x.replace(/^\d+ /u, "")));
  for (const [i, j] of [...pairs]) {
    if (cut.has(i)) continue;
    const [x, y] = [olds[i]?.text ?? "", all[j]?.text ?? ""];
    // The empty line that the other version put in is not one that lost its words.
    if (news?.spaced === true && x.trim() !== "" && y.trim() === "") {
      pairs.delete(i);
      continue;
    }
    if (x === y || similarity(bagOf(x), bagOf(y)) > 0.3) continue;
    // One like a line that the other version took out went as that did, and what stands in its place is new.
    if (goneThere.has(x)) {
      pairs.delete(i);
      continue;
    }
    const [there, back] = [
      all.find((q) => x.trim() !== "" && q.text === x && ![...pairs.values()].includes(q.index) && !apartB.has(q.index)),
      olds.find((o) => y.trim() !== "" && o.text === y && !pairs.has(o.index) && !apartA.has(o.index)),
    ];
    if (there === undefined && back === undefined) continue;
    pairs.delete(i);
    if (there !== undefined) pairs.set(i, there.index);
    if (back !== undefined) pairs.set(back.index, j);
  }
  const taken = new Set(pairs.values());
  // One that went elsewhere has its words still, or most of them, or most of those the other version gave it.
  const becameOf = new Map([...(news?.was ?? [])].map(([is, was]) => [was, is] as const));
  for (const enough of [1, 0.6])
    for (const x of xs) {
      if (pairs.has(x.index) || x.text.trim() === "") continue;
      const said = [x.text, becameOf.get(x.text) ?? x.text];
      const alike = (q: Item): number => (q.text === x.text ? 1 : Math.max(...said.map((text) => similarity(bagOf(text), bagOf(q.text)))) * 0.99);
      const y = ys.filter((q) => !taken.has(q.index) && alike(q) >= enough).sort((p, q) => alike(q) - alike(p))[0];
      if (y === undefined) continue;
      pairs.set(x.index, y.index);
      taken.add(y.index);
    }
  // Of lines that read alike, the ones that the other version took out are those that are gone here too.
  const said = olds.map((x) => x.text);
  const isGoneThere = (i: number): boolean => news?.gone?.has(whichOf(said, i)) === true;
  for (const i of said.keys()) {
    if (pairs.has(i) || apartA.has(i) || isGoneThere(i) || said[i]?.trim() === "") continue;
    const other = said.findIndex((text, k) => text === said[i] && isGoneThere(k) && all[pairs.get(k) ?? -1]?.text === text);
    if (other < 0) continue;
    const swapped = new Map([...pairs].map(([a_, b_]) => [a_ === other ? i : a_, b_] as const));
    if (outOfOrder([...swapped]).size > outOfOrder([...pairs]).size) continue;
    pairs.set(i, pairs.get(other) ?? 0);
    pairs.delete(other);
  }
  return { pairs, cuts };
}

/** What of `a` in the pairs does not stand in the order of the others: as few as can be. */
export function outOfOrder(pairs: readonly (readonly [number, number])[]): Set<number> {
  const kept = new Set(increasing([...pairs].sort((x, y) => x[0] - y[0])).map(([i]) => i));
  return new Set(pairs.map(([i]) => i).filter((i) => !kept.has(i)));
}

/** What a body is, whatever its words: the notes, a cell, a kind of placeholder, or a box of the slide's own. */
function sortOf(x: BodyAt): string {
  if ("notes" in x.at) return "notes";
  if (x.at.cell !== undefined) return "cell";
  const ph = x.slide === null ? null : (pieceAt(x.slide.pieces, x.at.piece)?.placeholder ?? null);
  return ph === null ? "box" : ph.type;
}

export function runProperties(x: BodyAt, p: number, i: number): Properties {
  const r = x.body.paragraphs[p]?.runs[i];
  const t = x.side.tokens(x.part);
  const mark = r === undefined ? x.body.paragraphs[p]?.src.token : undefined;
  // Past the last run, what the paragraph's end mark states.
  const el = r !== undefined ? kid(t, r.src.token, "rPr", A) : mark === undefined ? undefined : kid(t, mark, "endParaRPr", A);
  const stated = x.side.stated(x.part, el, RUN);
  const plainFill = stated.get("fill")?.startsWith("<a:solidFill") ?? true;
  const seen = x.slide === null ? new Map<string, Seen>() : new Map(runSeen(x.side.s, x.slide, x.at, p, i, r, plainFill));
  const link = r === undefined || r.kind === "math" ? undefined : r.props.link;
  // Where a link leads is said by what both decks call it; the resolver knows a part's name alone.
  seen.set("link", link === undefined ? "" : link.rel === null ? (link.action ?? "") : x.side.target(x.part, link.rel));
  return { stated, seen, of: `${sortOf(x)} ${x.body.paragraphs[p]?.level ?? 1}`, unit: `${x.part} ${x.body.paragraphs[p]?.src.from ?? 0}` };
}

export function paraProperties(x: BodyAt, p: number): Properties {
  const para = x.body.paragraphs[p];
  if (para === undefined) return { stated: new Map(), seen: new Map() };
  const t = x.side.tokens(x.part);
  const stated = x.side.stated(x.part, kid(t, para.src.token, "pPr", A), PARA);
  // What a paragraph states for its runs is compared on the runs.
  const own = new Map([...stated].filter(([key]) => key !== "defRPr"));
  return { stated: own, seen: x.slide === null ? new Map() : paraSeen(x.side.s, x.slide, x.at, p, para), of: `${sortOf(x)} ${para.level}` };
}

/** The properties of a row's run; of a row without words, those of its paragraph's end. */
export const looksOn = (row: Row, i: number): Properties => runProperties(row.of, row.runs[i]?.para ?? row.paras[0] ?? 0, row.runs[i]?.at ?? 0);

/** The looks of the words between the regions, run by run of both. `asStated`: also where they look alike, as what they take from round them is about to change. */
export function looksOf(ctx: Ctx, x: Row, y: Row, regions: readonly Region[], asStated = false): LookDiff[] {
  const [sa, sb] = [x.starts, y.starts];
  const all = new Map<string, PropDiff[]>();
  const between = (i: number, j: number): PropDiff[] => {
    const had = all.get(`${i} ${j}`);
    if (had !== undefined) return had;
    const plain = (r: Properties): Properties => (asStated ? { stated: r.stated, seen: new Map() } : r);
    const made = ctx.differing("run", plain(looksOn(x, i)), plain(looksOn(y, j)));
    all.set(`${i} ${j}`, made);
    return made;
  };
  const out: LookDiff[] = [];
  const kept = (from: number, to: number, shift: number): void => {
    for (let at = from; at < to;) {
      const [i, j] = [runAt(x, at), runAt(y, at + shift)];
      const end = Math.min(to, sa[i + 1] ?? to, (sb[j + 1] ?? to + shift) - shift);
      for (const d of x.runs[i]?.run === null ? [] : between(i, j)) {
        const last = out.findLast((o) => o.key === d.key);
        if (last !== undefined && last.to === at && last.fromB + (last.to - last.from) === at + shift && last.a === d.a && last.b === d.b)
          out[out.indexOf(last)] = { ...last, to: end };
        else out.push({ ...d, from: at, to: end, fromB: at + shift });
      }
      at = Math.max(end, at + 1);
    }
  };
  let [at, shift] = [0, 0];
  for (const r of regions) {
    kept(at, r.from, shift);
    at = r.to;
    shift += r.text.length - (r.to - r.from);
  }
  kept(at, sa.at(-1) ?? 0, shift);
  // Blanks show no look but what is drawn under or behind them.
  const words = x.text.replaceAll("↵", " ");
  const drawnOnBlanks = new Set(["run underline", "run strike", "run highlight", "run link", "run size"]);
  return out.filter((d) => words.slice(d.from, d.to).trim() !== "" || (drawnOnBlanks.has(d.key) && !ctx.rewritten));
}

/** Whether two paragraphs are written alike to the letter, and hold no relationship that could lead elsewhere. */
function writtenAlike(x: BodyAt, y: BodyAt, a: number, b: number): boolean {
  const [p, q] = [x.body.paragraphs[a]?.src, y.body.paragraphs[b]?.src];
  if (p === undefined || q === undefined || p.to - p.from !== q.to - q.from) return false;
  const own = x.side.tokens(x.part).source.slice(p.from, p.to);
  return own === y.side.tokens(y.part).source.slice(q.from, q.to) && !own.includes(" r:");
}

function pairOf(ctx: Ctx, x: BodyAt, y: BodyAt, a: number, b: number, moved: boolean): ParaPair {
  if (!ctx.rewritten && writtenAlike(x, y, a, b)) return { a, b, moved, regions: [], looks: [], props: [] };
  const [p, q] = [rowOf(x, [a]), rowOf(y, [b])];
  const [was, now] = [p.text, q.text];
  // A program that writes a deck anew may leave a blank at a line's end, which nobody sees, or lose an equation.
  const isSame = was === now || (ctx.rewritten && (was.trimEnd() === now.trimEnd() || was.includes("⟦math⟧") !== now.includes("⟦math⟧")));
  const regions = isSame ? [] : wordRegions(was, 0, now, true);
  const isBlank = was.trim() === "" && now.trim() === "";
  const props = ctx.differing("paragraph", paraProperties(x, a), paraProperties(y, b));
  return { a, b, moved, regions, looks: looksOf(ctx, p, q, regions), props: isBlank && ctx.rewritten ? [] : props };
}

/** A pair of a deck written anew without the looks of its words, where that program gives them all its own. */
const wordsAlone = (k: ParaPair): ParaPair => ({ ...k, looks: [], props: [] });

/** `own`: the program that wrote one of the decks anew gives these words looks of its own, as those of all notes. */
export function compareBodies(ctx: Ctx, x: BodyAt, y: BodyAt, own = false): BodyDiff {
  const { pairs, cuts } = pairParagraphs(x.body, y.body, x.slide === null ? null : (ctx.news?.on.get(x.slide.key)?.lines ?? null));
  const moved = outOfOrder([...pairs]);
  const taken = new Set(pairs.values());
  const at = (n: number): number[] => Array.from({ length: n }, (_, k) => k);
  const isEmpty = [x, y].every(({ body }) => body.paragraphs.every((p) => plainText(p).trim() === ""));
  // A cell that nobody wrote in may hold no paragraph at all.
  const isUntyped = isEmpty && [x, y].some(({ body }) => body.paragraphs.length === 0);
  if (isEmpty && (ctx.rewritten || isUntyped)) return { pairs: [], gone: [], added: [], cuts: [] };
  return {
    pairs: [...pairs].sort((p, q) => p[0] - q[0]).map(([a, b]) => {
      const k = pairOf(ctx, x, y, a, b, moved.has(a));
      return own && ctx.rewritten ? wordsAlone(k) : k;
    }),
    gone: at(x.body.paragraphs.length).filter((k) => !pairs.has(k)),
    added: at(y.body.paragraphs.length).filter((k) => !taken.has(k)),
    cuts,
  };
}

/** The words of a box that has no text body in the other deck, as words typed in it or taken out of it; null for none. */
export function bodyAlone(a: TextBody | null, b: TextBody | null): BodyDiff | null {
  const paragraphs = (a ?? b)?.paragraphs ?? [];
  if (paragraphs.every((p) => plainText(p).trim() === "")) return null;
  const first = paragraphs[0] === undefined ? "" : plainText(paragraphs[0]);
  const region: Region = a === null ? { from: 0, to: 0, text: first } : { from: 0, to: first.length, text: "" };
  const others = paragraphs.map((_, k) => k).slice(1);
  return { pairs: [{ a: 0, b: 0, moved: false, regions: first === "" ? [] : [region], looks: [], props: [] }], gone: a === null ? [] : others, added: a === null ? others : [], cuts: [] };
}

/** A body's list style in one spelling: what its paragraphs take where they state nothing. */
export function listSaid(x: BodyAt): string | null {
  const s = x.side.spelling(x.part);
  const el = kid(s.t, x.body.src.token, "lstStyle", A);
  const said = el === undefined ? "" : canon(s, el);
  return said === "" || said === "<a:lstStyle></>" ? null : said;
}
