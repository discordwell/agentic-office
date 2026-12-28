// One paragraph of theirs brought onto the one it became in now: the words that theirs changed, where now changed
// others; the looks that theirs gave, on the words now still has; and the paragraph's own properties. A new word looks
// as the word beside it in now does, but for what theirs made different between the two.
import type { Act, Place } from "../deck-compare/acts.ts";
import type { PropDiff } from "../deck-compare/ctx.ts";
import { looksSame } from "../deck-compare/seen.ts";
import { PARA, RUN } from "../deck-compare/stated.ts";
import { runProperties, runStarts, type BodyAt, type LookDiff, type ParaPair } from "../deck-compare/text.ts";
import type { Region } from "../ops/diff.ts";
import { plainText } from "../pieces/text.ts";
import type { ParagraphModel, RunModel } from "../pml/index.ts";
import { A, kid } from "../pml/xml.ts";
import { elementRange } from "../xml/access.ts";
import { escapeText } from "../xml/escape.ts";
import { childNamed, elAt, isBare, withKeys, writeEl } from "./edit.ts";
import type { Merge } from "./merge.ts";

export const keysOf = (props: readonly PropDiff[]): Set<string> => new Set(props.map((d) => d.key.slice(d.key.indexOf(" ") + 1)));

/** Whether two sides made one thing of a property. */
export const sameEnd = (x: PropDiff, y: PropDiff): boolean => x.b === y.b || (x.seenB !== null && y.seenB !== null && looksSame(x.seenB, y.seenB));

/** The keys of theirs that go onto now: those it left as they were, or where theirs is to stand. */
export function wantedKeys(m: Merge, act: Act | null, theirs: readonly PropDiff[], now: readonly PropDiff[], at: Place | null): Set<string> {
  if (act === null) return new Set();
  const own = new Map(now.map((d) => [d.key, d] as const));
  return keysOf(
    theirs.filter((d) => {
      const other = own.get(d.key);
      if (other === undefined) return true;
      return !sameEnd(d, other) && m.clash(act, at);
    }),
  );
}

/** Words of now that give way to words of theirs, by their places in each. */
interface Swap {
  readonly from: number;
  readonly to: number;
  readonly fromB: number;
  readonly toB: number;
  /** The word in the base whose look those of theirs are told from. */
  readonly beside: number;
}

/** Where a place in the base's words stands in now's. `past`: behind what now put in at that very place. */
function placeIn(regions: readonly Region[], at: number, past: boolean): number {
  let shift = 0;
  for (const r of regions) if (r.to < at || (r.to === at && (r.from < r.to || past))) shift += r.text.length - (r.to - r.from);
  return at + shift;
}

const LETTER = /[\p{L}\p{N}]/u;
/** Whether words of now hold those of theirs, whole: theirs came over before, and more was written beside them. */
export function holds(now: string, theirs: string): boolean {
  if (theirs.trim() === "") return now === theirs;
  for (let at = now.indexOf(theirs); at >= 0; at = now.indexOf(theirs, at + 1)) {
    const cuts = (x: string, y: string): boolean => LETTER.test(x) && LETTER.test(y);
    const end = at + theirs.length;
    if (!cuts(now.charAt(at - 1), theirs.charAt(0)) && !cuts(theirs.at(-1) ?? "", now.charAt(end))) return true;
  }
  return false;
}

/**
 * Now's regions, each cut into its words where one of them is what theirs made of that very word: both did the one, and
 * now did the others by itself.
 */
function cutLike(base: string, now: readonly Region[], theirs: readonly Region[]): Region[] {
  const wordsIn = (text: string, from: number): { readonly word: string; readonly at: number }[] => [...text.matchAll(/\S+/gu)].map((m) => ({ word: m[0], at: from + m.index }));
  return now.flatMap((n): readonly Region[] => {
    const [was, is] = [wordsIn(base.slice(n.from, n.to), n.from), wordsIn(n.text, 0)];
    if (was.length < 2 || was.length !== is.length) return [n];
    const each = was.flatMap((w, k): Region[] => (w.word === is[k]?.word ? [] : [{ from: w.at, to: w.at + w.word.length, text: is[k]?.word ?? "" }]));
    return each.some((e) => theirs.some((t) => t.from === e.from && t.to === e.to && t.text === e.text)) ? each : [n];
  });
}

const touch = (r: Region, n: Region): boolean => {
  // Words that both put in at one place stand there both.
  if (r.from === r.to && n.from === n.to) return false;
  if (r.from === r.to) return n.from < r.from && r.from < n.to;
  if (n.from === n.to) return r.from < n.from && n.from < r.to;
  return r.from < n.to && n.from < r.to;
};

/** What the looks of a paragraph say of a place in its words. */
interface Looks {
  /** Whether now draws all of these words in one run. */
  readonly isOne: (from: number, to: number) => boolean;
  /** Whether theirs left the look of the base's word at this place as it was. */
  readonly isKept: (base: number, theirs: number) => boolean;
}

/** A region without the letters that its old and its new words begin and end with alike. */
function trimmed(base: string, r: Region, fromB: number): { readonly from: number; readonly to: number; readonly fromB: number; readonly toB: number } {
  const was = base.slice(r.from, r.to);
  const most = Math.min(was.length, r.text.length);
  let head = 0;
  while (head < most && was[head] === r.text[head]) head++;
  let tail = 0;
  while (tail < most - head && was.at(-1 - tail) === r.text.at(-1 - tail)) tail++;
  // No letter of two units, as an emblem, is cut in half.
  const half = (s: string, at: number): boolean => /[\uDC00-\uDFFF]/u.test(s.charAt(at));
  if (half(was, head) || half(r.text, head)) head = Math.max(0, head - 1);
  if (tail > 0 && (half(was, was.length - tail) || half(r.text, r.text.length - tail))) tail--;
  return { from: r.from + head, to: r.to - tail, fromB: fromB + head, toB: fromB + r.text.length - tail };
}

/** The changes of theirs as swaps in now's words; where now changed the same words, whose stand is asked once. */
function swapsOf(m: Merge, act: Act | null, base: string, theirs: readonly Region[], own: readonly Region[], at: Place, looks: Looks): Swap[] {
  if (act === null) return [];
  const now = cutLike(base, own, theirs);
  const out: Swap[] = [];
  let shift = 0;
  const placed = theirs.map((r) => {
    const fromB = r.from + shift;
    shift += r.text.length - (r.to - r.from);
    return { r, fromB, toB: fromB + r.text.length };
  });
  const done = new Set<Region>();
  for (const p of placed) {
    if (done.has(p.r)) continue;
    // All changes of both that lie on each other are one.
    const [mine, others] = [[p], [] as Region[]];
    for (let grew = true; grew;) {
      grew = false;
      // Two that both filled an empty line wrote its words, and not beside one another.
      for (const n of now) if (!others.includes(n) && (base.trim() === "" || mine.some((x) => touch(x.r, n)))) grew = others.push(n) > 0;
      for (const x of placed) if (!mine.includes(x) && others.some((n) => touch(x.r, n))) grew = mine.push(x) > 0;
    }
    for (const x of mine) done.add(x.r);
    const [from, to] = [Math.min(...mine.map((x) => x.r.from), ...others.map((n) => n.from)), Math.max(...mine.map((x) => x.r.to), ...others.map((n) => n.to))];
    // Both put words in at one place: now's stand first.
    const isBeside = p.r.from === p.r.to && now.some((n) => n.from === n.to && n.from === p.r.from);
    // New words of theirs that now has at that place, also where it wrote the word beside them.
    const isAt = (n: Region): boolean => (n.from <= p.r.from && p.r.from <= n.to) || (n.to < p.r.from && base.slice(n.to, p.r.from).trim() === "") || (p.r.from < n.from && base.slice(p.r.from, n.from).trim() === "");
    if (p.r.from === p.r.to && now.some((n) => isAt(n) && n.text !== "" && holds(n.text, p.r.text.trim() === "" ? p.r.text : p.r.text.trim()) && !base.slice(n.from, n.to).includes(p.r.text.trim()))) continue;
    // A word that theirs took out and that now has no more: what now wrote there stands.
    const wentOut = base.slice(p.r.from, p.r.to).trim();
    const start = base.indexOf(wentOut, p.r.from);
    if (p.r.text.trim() === "" && wentOut !== "" && now.some((n) => n.from <= start && start + wentOut.length <= n.to && n.text.trim() !== "" && !holds(n.text, wentOut))) continue;
    const besideOf = (a: number, b: number): number => (a < b ? a : Math.max(0, a - 1));
    if (others.length === 0) {
      // Clashes are told by whole words. Written are the letters that differ, where the word has several looks in now
      // that theirs left alone, so that the others keep theirs.
      const cut = trimmed(base, p.r, p.fromB);
      const isPlain = looks.isOne(placeIn(now, p.r.from, true), placeIn(now, p.r.to, false)) || !looks.isKept(p.r.from, p.fromB) || !looks.isKept(p.r.to - 1, p.toB - 1);
      const { from: a, to: b, fromB, toB } = isPlain ? { from: p.r.from, to: p.r.to, fromB: p.fromB, toB: p.toB } : cut;
      const isNew = a === b;
      if (isBeside) m.beside(at);
      const start = placeIn(now, a, true);
      out.push({ from: start, to: isNew ? start : placeIn(now, b, false), fromB, toB, beside: besideOf(a, b) });
      continue;
    }
    const beside = besideOf(p.r.from, p.r.to);
    const made = (rs: readonly Region[]): string => {
      let [text, k] = ["", from];
      for (const r of [...rs].sort((x, y) => x.from - y.from)) [text, k] = [text + base.slice(k, r.from) + r.text, r.to];
      return text + base.slice(k, to);
    };
    if (holds(made(others), made(mine.map((x) => x.r))) || !m.clash(act, at)) continue;
    const first = mine.reduce((x, y) => (x.r.from <= y.r.from ? x : y));
    const last = mine.reduce((x, y) => (x.r.to >= y.r.to ? x : y));
    out.push({ from: placeIn(now, from, false), to: placeIn(now, to, true), fromB: first.fromB - (first.r.from - from), toB: last.toB + (to - last.r.to), beside });
  }
  return out.sort((x, y) => x.from - y.from);
}

interface Look {
  readonly from: number;
  readonly to: number;
  readonly key: string;
  readonly run: number;
}

/** The looks theirs gave to words, by the places of those words in now. */
function looksOf(m: Merge, act: Act | null, k: ParaPair, n: ParaPair | null, base: ParagraphModel, theirs: BodyAt, at: Place): Look[] {
  if (act === null) return [];
  const starts = runStarts(theirs.body.paragraphs[k.b] as ParagraphModel);
  const regions = n?.regions ?? [];
  // A look that theirs gave to all words of the line is one of the line: what now wrote in it has it too.
  const words = plainText(base).length;
  const ofLine = new Set([...Map.groupBy(k.looks, (l) => l.key)].flatMap(([key, ls]) => {
    const parts = [...ls].sort((x, y) => x.from - y.from);
    return words > 0 && parts[0]?.from === 0 && parts.at(-1)?.to === words && parts.every((l, i) => i === 0 || l.from === parts[i - 1]?.to) ? [key] : [];
  }));
  return k.looks.flatMap((l): Look[] => {
    const other = n?.looks.find((o: LookDiff) => o.key === l.key && o.from < l.to && l.from < o.to);
    if (other !== undefined && (sameEnd(l, other) || !m.clash(act, at))) return [];
    const run = starts.findLastIndex((s, i) => s <= l.fromB && i < starts.length - 1);
    const all = ofLine.has(l.key);
    return [{ from: placeIn(regions, l.from, !(all && l.from === 0)), to: placeIn(regions, l.to, all), key: l.key.slice(4), run }];
  });
}

const runAt = (starts: readonly number[], at: number): number => Math.max(0, starts.findLastIndex((s, i) => s <= at && i < starts.length - 1));

/** `now` with `n`'s paragraph as theirs would have it; null where nothing of it comes over. `n`: what now did to it. */
export function mergedParagraph(m: Merge, k: ParaPair, n: ParaPair | null, base: BodyAt, theirs: BodyAt, now: BodyAt, acts: { readonly text: Act | null; readonly format: Act | null }, at: Place): string | null {
  const [pb, pt, pn] = [base.body.paragraphs[k.a], theirs.body.paragraphs[k.b], now.body.paragraphs[n?.b ?? k.a]] as [ParagraphModel, ParagraphModel, ParagraphModel];
  const [sn, st, sb] = [runStarts(pn), runStarts(pt), runStarts(pb)];
  const swaps = swapsOf(m, acts.text, plainText(pb), k.regions, n?.regions ?? [], at, {
    isOne: (from, to) => from >= to || runAt(sn, from) === runAt(sn, to - 1),
    isKept: (a, b) => m.rule.differing("run", runProperties(base, k.a, runAt(sb, Math.max(0, a))), runProperties(theirs, k.b, runAt(st, Math.max(0, b)))).length === 0,
  });
  const looks = looksOf(m, acts.format, k, n, pb, theirs, at);
  const own = wantedKeys(m, acts.format, k.props, n?.props ?? [], at);
  if (swaps.length + looks.length + own.size === 0) return null;
  const [t, tt] = [now.side.tokens(now.part), theirs.side.tokens(theirs.part)];
  const carried = (xml: string): string => m.carrier.markup(xml, theirs.part, now.part);
  const rPrOf = (tokens: typeof t, r: RunModel | undefined): number | undefined => (r === undefined ? undefined : kid(tokens, r.src.token, "rPr", A));
  const source = (r: RunModel): string => t.source.slice(r.src.from, r.src.to);

  /** A run's properties in now, with these of theirs. */
  const looked = (el: number | undefined, sets: readonly { readonly key: string; readonly run: number }[]): string => {
    let pr = elAt(t, el, "a:rPr");
    for (const [run, of] of Map.groupBy(sets, (s) => s.run)) pr = withKeys(pr, RUN, new Set(of.map((s) => s.key)), { t: tt, el: rPrOf(tt, pt.runs[run]) }, carried);
    return isBare(pr) ? "" : writeEl({ ...pr, qname: "a:rPr" });
  };
  const written = (r: RunModel, words: string, props: string): string => {
    if (r.kind === "text") return words === "" ? "" : `<a:r>${props}<a:t>${escapeText(words)}</a:t></a:r>`;
    if (r.kind === "break") return props === "" ? "<a:br/>" : `<a:br>${props}</a:br>`;
    return "";
  };

  const end = childNamed(t, pn.src.token, "endParaRPr");
  /** Words of theirs, each looking as the word beside them does in now, but for what theirs has them look otherwise. */
  const brought = ({ from, to, fromB, toB, beside }: Swap): string => {
    const near = from < to ? from : Math.max(0, from - 1);
    const run = pn.runs.length === 0 ? undefined : pn.runs[runAt(sn, near)];
    const besideRun = pb.runs.length === 0 ? pb.runs.length : runAt(sb, beside);
    let out = "";
    for (let i = 0; i < pt.runs.length; i++) {
      const [a, b] = [Math.max(st[i] ?? 0, fromB), Math.min(st[i + 1] ?? 0, toB)];
      const r = pt.runs[i];
      if (r === undefined || a >= b) continue;
      const other = m.rule.differing("run", runProperties(base, k.a, besideRun), runProperties(theirs, k.b, i)).filter((d) => m.rule.isChange(d));
      const props = looked(run === undefined ? end : rPrOf(t, run), [...keysOf(other)].map((key) => ({ key, run: i })));
      if (r.kind === "text" || r.kind === "break") out += written(r, r.kind === "text" ? r.text.slice(a - (st[i] ?? 0), b - (st[i] ?? 0)) : "", props);
      else {
        const xml = carried(tt.source.slice(r.src.from, r.src.to));
        out += r.kind === "field" ? xml.replace(/<a:rPr\b[^>]*?(?:\/>|>.*?<\/a:rPr>)/su, props) : xml;
      }
    }
    return out;
  };

  const cuts = new Set<number>([...sn, ...swaps.flatMap((s) => [s.from, s.to]), ...looks.flatMap((l) => [l.from, l.to])]);
  const points = [...cuts].sort((x, y) => x - y);
  let out = "";
  const putIn = (at_: number): void => {
    for (const s of swaps) if (s.from === at_) out += brought(s);
  };
  for (const [i, from] of points.entries()) {
    putIn(from);
    const to = points[i + 1];
    if (to === undefined || swaps.some((s) => s.from <= from && to <= s.to)) continue;
    const r = pn.runs[runAt(sn, from)];
    if (r === undefined) continue;
    const start = sn[runAt(sn, from)] ?? 0;
    const sets = looks.filter((l) => l.from <= from && to <= l.to);
    const isWhole = from === start && to === (sn[runAt(sn, from) + 1] ?? to);
    if (sets.length === 0 && isWhole) out += source(r);
    else if (r.kind === "text") out += written(r, r.text.slice(from - start, to - start), looked(rPrOf(t, r), sets));
    else if (r.kind === "math") out += source(r);
    else out += r.kind === "break" ? written(r, "", looked(rPrOf(t, r), sets)) : source(r).replace(/<a:rPr\b[^>]*?(?:\/>|>.*?<\/a:rPr>)/su, looked(rPrOf(t, r), sets));
  }
  // Runs of no words draw nothing, but one may hold the look of what is typed next.
  const pPr = childNamed(t, pn.src.token, "pPr");
  const ofPara = own.size === 0 ? null : withKeys(elAt(t, pPr, "a:pPr"), PARA, own, { t: tt, el: childNamed(tt, pt.src.token, "pPr") }, carried);
  const kept = (el: number | undefined): string => {
    if (el === undefined) return "";
    const { from, to } = elementRange(t, el);
    return t.source.slice(from, to);
  };
  const open = /^<a:p\b[^>]*?(?=\/?>)/u.exec(t.source.slice(pn.src.from, pn.src.to))?.[0] ?? "<a:p";
  const last = pn.runs.at(-1);
  // A paragraph that lost its words keeps the look they had for those to come.
  const ending = end === undefined && out === "" && last !== undefined ? looked(rPrOf(t, last), []).replace(/^<a:rPr/u, "<a:endParaRPr").replace(/<\/a:rPr>$/u, "</a:endParaRPr>") : kept(end);
  return `${open}>${ofPara === null ? kept(pPr) : isBare(ofPara) ? "" : writeEl(ofPara)}${out}${ending}</a:p>`;
}
