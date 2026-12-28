// A paragraph of theirs brought onto the one it became in now: the words that theirs changed, where now changed others;
// the looks that theirs gave, on the words now still has; and the paragraph's own properties. A new word looks as the word
// beside it in now does, but for what theirs made different between the two. Where a side cut a line in two or made one of
// two, the paragraphs that this goes through are one row of words, the end of each a sign in it that comes and goes as a
// word does.
import type { Act, Place } from "../deck-compare/acts.ts";
import type { PropDiff } from "../deck-compare/ctx.ts";
import { looksSame } from "../deck-compare/seen.ts";
import { PARA, RUN } from "../deck-compare/stated.ts";
import { looksOn, paraProperties, runAt, type LookDiff, type Row } from "../deck-compare/text.ts";
import type { Region } from "../ops/diff.ts";
import type { RunModel } from "../pml/index.ts";
import { A, kid } from "../pml/xml.ts";
import { diffOf, stretchesOf, wordsOf, type Span, type Stretch, type Word } from "../threeway/index.ts";
import { elementRange } from "../xml/access.ts";
import { escapeText } from "../xml/escape.ts";
import { childNamed, elAt, isBare, withKeys, writeEl, type El } from "./edit.ts";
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
}

/** Where a place in the base's words stands in now's. `past`: behind what now put in at that very place. */
function placeIn(regions: readonly Region[], at: number, past: boolean): number {
  let shift = 0;
  for (const r of regions) if (r.to < at || (r.to === at && (r.from < r.to || past))) shift += r.text.length - (r.to - r.from);
  return at + shift;
}

/** The place in the base's words that a place in now's was at; of a word that now put in, that of the word it took the place of. */
function placeBack(regions: readonly Region[], at: number): number {
  let shift = 0;
  for (const r of regions) {
    const start = r.from + shift;
    if (at < start) break;
    if (at < start + r.text.length) return Math.min(r.from + at - start, Math.max(r.from, r.to - 1));
    shift += r.text.length - (r.to - r.from);
  }
  return at - shift;
}

/** How many letters two words begin with alike, and end with. */
function alikeEnds(was: string, is: string): readonly [head: number, tail: number] {
  const most = Math.min(was.length, is.length);
  let head = 0;
  while (head < most && was[head] === is[head]) head++;
  let tail = 0;
  while (tail < most - head && was.at(-1 - tail) === is.at(-1 - tail)) tail++;
  // No letter of two units, as an emblem, is cut in half.
  const half = (s: string, at: number): boolean => /[\uDC00-\uDFFF]/u.test(s.charAt(at));
  if (half(was, head) || half(is, head)) head = Math.max(0, head - 1);
  if (tail > 0 && (half(was, was.length - tail) || half(is, is.length - tail))) tail--;
  return [head, tail];
}

/** A row's words, a field and an equation as objects among them, and where each begins in its text. */
function wordsAt(row: Row): { readonly words: readonly Word[]; readonly at: readonly number[] } {
  const words: Word[] = [];
  let text = "";
  const flush = (): void => {
    words.push(...wordsOf(text));
    text = "";
  };
  for (const [i, { run }] of row.runs.entries()) {
    if (run?.kind === "text") {
      text += run.text;
      continue;
    }
    flush();
    words.push({ key: row.text.slice(row.starts[i], row.starts[i + 1]), kind: run === null || run.kind === "break" ? "space" : "object" });
  }
  flush();
  const at = [0];
  for (const w of words) at.push((at.at(-1) ?? 0) + w.key.length);
  return { words, at };
}
const weightOf = (key: string): number => (/[\p{L}\p{N}]/u.test(key) ? 2 + Math.min(key.length, 8) : 1);

/** What one side did to the words of a row: theirs, or now. */
export interface RowDiff {
  readonly regions: readonly Region[];
  readonly looks: readonly LookDiff[];
}
/** The three rows, what each side did, and which of theirs' acts each part of it is. */
export interface Rows {
  readonly base: Row;
  readonly theirs: Row;
  readonly now: Row;
  readonly did: RowDiff;
  readonly own: RowDiff;
  /** The acts on words, each by its paragraph in either row; none where the words are not asked for. */
  readonly texts: readonly { readonly act: Act; readonly base: number | null; readonly theirs: number | null }[];
  /** By a paragraph of now, theirs' properties for it. */
  readonly props: ReadonlyMap<number, { readonly theirs: number; readonly keys: ReadonlySet<string> }>;
  /** The act on the look of a paragraph of the base; null where it is not asked for. */
  readonly look: (base: number) => Act | null;
  /** A paragraph of now, for a clash. */
  readonly at: (now: number) => Place;
}

/** The paragraphs of a row that a stretch of its text goes through. */
const parasOf = (row: Row, from: number, to: number): Set<number> => new Set(row.runs.length === 0 ? row.paras : row.runs.slice(runAt(row, from), runAt(row, Math.max(from, to - 1)) + 1).map((r) => r.para));

/** Where words of theirs come into now's: what theirs alone changed, and what is to stand of theirs where both did. */
function swapsOf(m: Merge, { base, theirs, now, did, texts, at }: Rows): Swap[] {
  if (texts.length === 0) return [];
  const [B, T, N] = [wordsAt(base), wordsAt(theirs), wordsAt(now)];
  const place = (of: readonly number[], i: number): number => of[i] ?? 0;
  /** Whether theirs left the look of the base's letter at a place as it was. */
  const isKept = (a: number, b: number): boolean => !m.rule.differing("run", looksOn(base, runAt(base, a)), looksOn(theirs, runAt(theirs, b))).some((d) => m.rule.isChange(d));
  const clash = (s: Stretch): boolean => {
    const [inBase, inTheirs, inNow] = [parasOf(base, place(B.at, s.base[0]), place(B.at, s.base[1])), parasOf(theirs, place(T.at, s.theirs[0]), place(T.at, s.theirs[1])), parasOf(now, place(N.at, s.now[0]), place(N.at, s.now[1]))];
    const met = texts.filter((x) => (x.base !== null && inBase.has(x.base)) || (x.theirs !== null && inTheirs.has(x.theirs)));
    const said = [base.text.slice(place(B.at, s.base[0]), place(B.at, s.base[1])), theirs.text.slice(place(T.at, s.theirs[0]), place(T.at, s.theirs[1])), now.text.slice(place(N.at, s.now[0]), place(N.at, s.now[1]))];
    // A line that a side cut is told whole, by all its pieces.
    const [first = 0, ...more] = now.paras.length > 1 ? now.paras : [...inNow];
    return (met.length === 0 ? texts.slice(0, 1) : met).map((x) => m.clash(x.act, at(first), s.wrote, { more: more.map(at), texts: said })).includes(true);
  };
  const stretches = stretchesOf(B.words, T.words, N.words);
  const swaps = stretches.flatMap((s): Swap[] => {
    if (s.by === "now" || s.by === "both" || (s.by === "clash" && !clash(s))) return [];
    const [mine, others] = [N.words.slice(...s.now), T.words.slice(...s.theirs)];
    // A word that both still have keeps the look it has in now.
    return diffOf(mine, others, weightOf).edits.map((e) => {
      const [from, to, fromB, toB] = [place(N.at, s.now[0] + e.from), place(N.at, s.now[0] + e.to), place(T.at, s.theirs[0] + e.a), place(T.at, s.theirs[0] + e.b)];
      const [out, come] = [mine.slice(e.from, e.to), others.slice(e.a, e.b)];
      // So do the letters that a word of several looks still has, where now left the word alone and theirs its looks.
      const [b0, b1] = [place(B.at, s.base[0] + e.from), place(B.at, s.base[0] + e.to)];
      const isWhole =
        s.by === "clash" ||
        runAt(now, from) === runAt(now, Math.max(from, to - 1)) ||
        [...out, ...come].some((w) => w.kind === "object") ||
        !isKept(b0, fromB) ||
        !isKept(Math.max(b0, b1 - 1), Math.max(fromB, toB - 1));
      const text = (some: readonly Word[]): string => some.map((w) => w.key).join("");
      const [head, tail] = isWhole ? [0, 0] : alikeEnds(text(out), text(come));
      return { from: from + head, to: to - tail, fromB: fromB + head, toB: toB - tail };
    });
  });
  return [...swaps, ...relooked()].sort((x, y) => x.from - y.from);

  /** Words that stay, and that the comparison has as new ones all the same: the look theirs gave them is no look of its own there. */
  function relooked(): Swap[] {
    const news: Span[] = [];
    let shift = 0;
    for (const r of did.regions) {
      if (r.text !== "") news.push([r.from + shift, r.from + shift + r.text.length]);
      shift += r.text.length - (r.to - r.from);
    }
    const out: Swap[] = [];
    if (news.length === 0) return out;
    /** From these words on, as many stand in all three rows. */
    const stay = (b: number, t: number, n: number, count: number): void => {
      for (let k = 0; k < count; k++) {
        const [from, to, fromB, toB] = [place(N.at, n + k), place(N.at, n + k + 1), place(T.at, t + k), place(T.at, t + k + 1)];
        if (!news.some(([x, y]) => x <= fromB && toB <= y) || isKept(place(B.at, b + k), fromB)) continue;
        const last = out.at(-1);
        if (last?.to === from && last.toB === fromB) out[out.length - 1] = { ...last, to, toB };
        else out.push({ from, to, fromB, toB });
      }
    };
    let [b, t, n] = [0, 0, 0];
    for (const s of stretches) {
      stay(b, t, n, s.base[0] - b);
      if (s.by === "theirs") {
        const { at: pairs } = diffOf(B.words.slice(...s.base), T.words.slice(...s.theirs), weightOf);
        for (const [i, j] of pairs.entries()) if (j >= 0) stay(s.base[0] + i, s.theirs[0] + j, s.now[0] + i, 1);
      }
      [b, t, n] = [s.base[1], s.theirs[1], s.now[1]];
    }
    stay(b, t, n, B.words.length - b);
    return out;
  }
}

interface Look {
  readonly from: number;
  readonly to: number;
  readonly key: string;
  readonly run: number;
}

/** The looks theirs gave to words, by the places of those words in now. */
function looksOf(m: Merge, { base, theirs, now, did, own, look, at }: Rows): Look[] {
  // A look that theirs gave to all words of the line is one of the line: what now wrote in it has it too.
  const words = base.text.length;
  const ofLine = new Set([...Map.groupBy(did.looks, (l) => l.key)].flatMap(([key, ls]) => {
    const parts = [...ls].sort((x, y) => x.from - y.from);
    return words > 0 && parts[0]?.from === 0 && parts.at(-1)?.to === words && parts.every((l, i) => i === 0 || l.from === parts[i - 1]?.to) ? [key] : [];
  }));
  return did.looks.flatMap((l): Look[] => {
    const act = look(base.runs[runAt(base, l.from)]?.para ?? base.paras[0] ?? 0);
    if (act === null) return [];
    const all = ofLine.has(l.key);
    const [from, to] = [placeIn(own.regions, l.from, !(all && l.from === 0)), placeIn(own.regions, l.to, all)];
    const other = own.looks.find((o) => o.key === l.key && o.from < l.to && l.from < o.to);
    if (other !== undefined && (sameEnd(l, other) || !m.clash(act, at([...parasOf(now, from, to)][0] ?? 0)))) return [];
    return [{ from, to, key: l.key.slice(4), run: runAt(theirs, l.fromB) }];
  });
}

/** A paragraph as it is written: its start tag, its properties, its runs and what marks its end. */
interface Written {
  readonly open: string;
  readonly props: El;
  /** The properties as now has them written, where they are those. */
  readonly asIs: string | null;
  runs: string;
  end: string;
}

/** The paragraphs of `now` as theirs would have them, each written out; null where nothing of theirs comes over. */
export function mergedParagraphs(m: Merge, rows: Rows): string[] | null {
  const { base, theirs, now, own } = rows;
  const [swaps, looks] = [swapsOf(m, rows), looksOf(m, rows)];
  if (swaps.length + looks.length === 0 && [...rows.props.values()].every((p) => p.keys.size === 0)) return null;
  const [t, tt] = [now.of.side.tokens(now.of.part), theirs.of.side.tokens(theirs.of.part)];
  const carried = (xml: string): string => m.carrier.markup(xml, theirs.of.part, now.of.part);
  const rPrOf = (tokens: typeof t, r: RunModel | null | undefined): number | undefined => (r == null ? undefined : kid(tokens, r.src.token, "rPr", A));
  const source = (r: RunModel): string => t.source.slice(r.src.from, r.src.to);
  const kept = (el: number | undefined): string => {
    if (el === undefined) return "";
    const { from, to } = elementRange(t, el);
    return t.source.slice(from, to);
  };
  const tokenOf = (row: Row, para: number): number => row.of.body.paragraphs[para]?.src.token ?? -1;
  const endOf = (para: number): number | undefined => childNamed(t, tokenOf(now, para), "endParaRPr");

  /** A run's properties in now, with these of theirs. */
  const looked = (el: number | undefined, sets: readonly { readonly key: string; readonly run: number }[]): string => {
    let pr = elAt(t, el, "a:rPr");
    for (const [run, of] of Map.groupBy(sets, (s) => s.run)) pr = withKeys(pr, RUN, new Set(of.map((s) => s.key)), { t: tt, el: rPrOf(tt, theirs.runs[run]?.run) }, carried);
    return isBare(pr) ? "" : writeEl({ ...pr, qname: "a:rPr" });
  };
  const written = (r: RunModel, words: string, props: string): string => {
    if (r.kind === "text") return words === "" ? "" : `<a:r>${props}<a:t>${escapeText(words)}</a:t></a:r>`;
    if (r.kind === "break") return props === "" ? "<a:br/>" : `<a:br>${props}</a:br>`;
    return "";
  };

  const begun = (para: number): Written => {
    const src = now.of.body.paragraphs[para]?.src;
    const pPr = childNamed(t, tokenOf(now, para), "pPr");
    const of = rows.props.get(para);
    const props = elAt(t, pPr, "a:pPr");
    const open = /^<a:p\b[^>]*?(?=\/?>)/u.exec(src === undefined ? "" : t.source.slice(src.from, src.to))?.[0] ?? "<a:p";
    if (of === undefined || of.keys.size === 0) return { open, props, asIs: kept(pPr), runs: "", end: "" };
    return { open, props: withKeys(props, PARA, of.keys, { t: tt, el: childNamed(tt, tokenOf(theirs, of.theirs), "pPr") }, carried), asIs: null, runs: "", end: "" };
  };
  const out = [begun(now.paras[0] ?? 0)];
  const last = (): Written => out.at(-1) as Written;
  /** A paragraph that lost its words keeps the look they had for those to come. */
  const ended = (r: RunModel | null | undefined): string => (r == null ? "" : looked(rPrOf(t, r), []).replace(/^<a:rPr/u, "<a:endParaRPr").replace(/<\/a:rPr>$/u, "</a:endParaRPr>"));

  /** Words of theirs, each looking as the word beside them does in now, but for what theirs has them look otherwise. */
  const bring = ({ from, to, fromB, toB }: Swap): void => {
    // At a paragraph's start the word beside is the one after.
    const isFirst = from === 0 || now.runs[runAt(now, from - 1)]?.run === null;
    const beside = from < to || isFirst ? from : from - 1;
    const near = runAt(now, beside);
    const run = now.runs[near]?.run;
    const besideRun = runAt(base, placeBack(own.regions, beside));
    for (const [i, { run: r, para }] of theirs.runs.entries()) {
      const start = theirs.starts[i] ?? 0;
      const [a, b] = [Math.max(start, fromB), Math.min(theirs.starts[i + 1] ?? 0, toB)];
      if (a >= b) continue;
      if (r === null) {
        // The line is cut here: what comes after it has the properties it had, but for what theirs has the second half have.
        const next = theirs.paras[theirs.paras.indexOf(para) + 1] ?? para;
        const keys = keysOf(m.rule.differing("paragraph", paraProperties(theirs.of, para), paraProperties(theirs.of, next)));
        const { open, props, asIs } = last();
        if (last().runs === "") last().end = ended(run);
        out.push({ open, ...(keys.size === 0 ? { props, asIs } : { props: withKeys(props, PARA, keys, { t: tt, el: childNamed(tt, tokenOf(theirs, next), "pPr") }, carried), asIs: null }), runs: "", end: "" });
        continue;
      }
      const other = m.rule.differing("run", looksOn(base, besideRun), looksOn(theirs, i)).filter((d) => m.rule.isChange(d));
      const props = looked(run == null ? endOf(now.runs[near]?.para ?? now.paras[0] ?? 0) : rPrOf(t, run), [...keysOf(other)].map((key) => ({ key, run: i })));
      if (r.kind === "text" || r.kind === "break") last().runs += written(r, r.kind === "text" ? r.text.slice(a - start, b - start) : "", props);
      else {
        const xml = carried(tt.source.slice(r.src.from, r.src.to));
        last().runs += r.kind === "field" ? xml.replace(/<a:rPr\b[^>]*?(?:\/>|>.*?<\/a:rPr>)/su, props) : xml;
      }
    }
  };

  const points = [...new Set([...now.starts, ...swaps.flatMap((s) => [s.from, s.to]), ...looks.flatMap((l) => [l.from, l.to])])].sort((x, y) => x - y);
  for (const [i, from] of points.entries()) {
    for (const s of swaps) if (s.from === from) bring(s);
    const to = points[i + 1];
    if (to === undefined || swaps.some((s) => s.from <= from && to <= s.to)) continue;
    const k = runAt(now, from);
    const [here, start] = [now.runs[k], now.starts[k] ?? 0];
    if (here === undefined) continue;
    const r = here.run;
    if (r === null) {
      const end = endOf(here.para);
      last().end = end === undefined && last().runs === "" ? ended(now.runs[k - 1]?.run) : kept(end);
      out.push(begun(now.paras[now.paras.indexOf(here.para) + 1] ?? here.para));
      continue;
    }
    const sets = looks.filter((l) => l.from <= from && to <= l.to);
    const isWhole = from === start && to === (now.starts[k + 1] ?? to);
    if ((sets.length === 0 && isWhole) || r.kind === "math") last().runs += source(r);
    else if (r.kind === "text") last().runs += written(r, r.text.slice(from - start, to - start), looked(rPrOf(t, r), sets));
    else last().runs += r.kind === "break" ? written(r, "", looked(rPrOf(t, r), sets)) : source(r).replace(/<a:rPr\b[^>]*?(?:\/>|>.*?<\/a:rPr>)/su, looked(rPrOf(t, r), sets));
  }
  const end = endOf(now.paras.at(-1) ?? 0);
  last().end = end === undefined && last().runs === "" ? ended(now.runs.at(-1)?.run) : kept(end);
  return out.map((p) => `${p.open}>${p.asIs ?? (isBare(p.props) ? "" : writeEl(p.props))}${p.runs}${p.end}</a:p>`);
}
