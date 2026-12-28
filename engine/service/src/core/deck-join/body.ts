// A text body of theirs brought onto now's: paragraphs both have merged, those theirs put in set behind the one they
// stand behind there, those it took out taken out, those it moved moved.
import type { Act, Place } from "../deck-compare/acts.ts";
import type { BodyAt, BodyDiff, ParaPair } from "../deck-compare/text.ts";
import { runProperties, paraProperties } from "../deck-compare/text.ts";
import { plainText } from "../pieces/text.ts";
import { A, kid } from "../pml/xml.ts";
import { childElements, elementRange, tagName } from "../xml/access.ts";
import { escapeText } from "../xml/escape.ts";
import { PARA, RUN } from "../deck-compare/stated.ts";
import { childNamed, elAt, isBare, withKeys, writeEl, type PartEdit } from "./edit.ts";
import { behindOwn, isInPlace, orderIn, type Merge } from "./merge.ts";
import { wroteInLine } from "./wrote.ts";
import { keysOf, mergedParagraph } from "./words.ts";

/** Which act each difference of a body is part of: its own, or in a table's cell the cell's. */
export interface BodyActs {
  pair(k: ParaPair, part: "moved" | "text" | "format"): Act | null;
  gone(n: number): Act | null;
  added(n: number): Act | null;
}
export const ownActs = (m: Merge, d: BodyDiff): BodyActs => ({
  pair: (k, part) => m.act(k, part),
  gone: (n) => m.act(d, `gone ${n}`),
  added: (n) => m.act(d, `added ${n}`),
});

function wordsAt(x: BodyAt, n: number): string {
  const p = x.body.paragraphs[n];
  return p === undefined ? "" : plainText(p);
}

/** A paragraph of theirs as it can stand in now: as it is written there, or, of a deck written anew, as its neighbour in now. */
function paragraphOf(m: Merge, theirs: BodyAt, now: BodyAt, n: number, beside: readonly [theirs: number, now: number] | null): string {
  const p = theirs.body.paragraphs[n];
  const tt = theirs.side.tokens(theirs.part);
  if (p === undefined) return "";
  const carried = (xml: string): string => m.carrier.markup(xml, theirs.part, now.part);
  const like = beside === null ? undefined : now.body.paragraphs[beside[1]];
  if (!m.rule.rewritten || beside === null || like === undefined) return carried(tt.source.slice(p.src.from, p.src.to));
  const t = now.side.tokens(now.part);
  const props = m.rule.differing("paragraph", paraProperties(theirs, beside[0]), paraProperties(theirs, n));
  const pPr = withKeys(elAt(t, childNamed(t, like.src.token, "pPr"), "a:pPr"), PARA, keysOf(props), { t: tt, el: childNamed(tt, p.src.token, "pPr") }, carried);
  const run = like.runs.find((r) => r.kind === "text");
  const rPr = run === undefined ? childNamed(t, like.src.token, "endParaRPr") : kid(t, run.src.token, "rPr", A);
  const first = theirs.body.paragraphs[beside[0]]?.runs.findIndex((r) => r.kind === "text") ?? -1;
  const runs = p.runs.map((r, i) => {
    if (r.kind === "math") return "";
    const keys = keysOf(m.rule.differing("run", runProperties(theirs, beside[0], Math.max(0, first)), runProperties(theirs, n, i)));
    const pr = withKeys(elAt(t, rPr, "a:rPr"), RUN, keys, { t: tt, el: kid(tt, r.src.token, "rPr", A) }, carried);
    const props_ = isBare(pr) ? "" : writeEl({ ...pr, qname: "a:rPr" });
    if (r.kind === "text") return `<a:r>${props_}<a:t>${escapeText(r.text)}</a:t></a:r>`;
    return r.kind === "break" ? `<a:br>${props_}</a:br>` : carried(tt.source.slice(r.src.from, r.src.to)).replace(/<a:rPr\b[^>]*?(?:\/>|>.*?<\/a:rPr>)/su, props_);
  });
  return `<a:p>${isBare(pPr) ? "" : writeEl(pPr)}${runs.join("")}</a:p>`;
}

/**
 * `t`: what theirs did to the base's body, `n`: what now did, null where it left it as it was. `at` names a paragraph
 * of now for a clash. Given back is where each paragraph of theirs stands in the body once it is written.
 */
export function mergeBody(m: Merge, t: BodyDiff, n: BodyDiff | null, base: BodyAt, theirs: BodyAt, now: BodyAt, acts: BodyActs, at: (paragraph: number) => Place): ReadonlyMap<number, number> {
  const e: PartEdit = m.edit(now.part);
  const own = new Map((n?.pairs ?? []).map((k) => [k.a, k] as const));
  const nowOf = (a: number): number | null => (n === null ? a : (own.get(a)?.b ?? null));
  const el = (k: number): number => now.body.paragraphs[k]?.src.token ?? -1;
  const back = new Map(t.pairs.map((k) => [k.b, k.a] as const));
  // Lines that come over leave the body with one, whatever goes.
  let left = now.body.paragraphs.length + t.added.filter((b) => acts.added(b) !== null).length;
  /** Paragraphs that theirs joined to the one before and that stay, as now wrote in them. */
  const kept = new Set<number>();

  const cut = new Set<number>();
  /** The paragraphs of theirs set in, each behind one of now, -1 the first. */
  const order: { readonly behind: number; readonly theirs: number }[] = [];
  /** The paragraphs of a body that has none, as a cell nobody wrote in. */
  const first: string[] = [];
  /** Where a paragraph of theirs goes: behind the nearest one before it there that now has too. */
  const put = (theirsAt: number, xml: string): void => {
    let behind = -1;
    for (let k = theirsAt - 1; k >= 0; k--) {
      const a = back.get(k);
      const to = a === undefined || cut.has(a) ? null : nowOf(a);
      if (a !== undefined && to !== null) {
        behind = behindOwn(a, to, n);
        break;
      }
    }
    if (behind < 0) behind = behindOwn(-1, -1, n);
    if (behind >= 0) e.after(el(behind), xml);
    order.push({ behind, theirs: theirsAt });
    if (behind >= 0) return;
    if (now.body.paragraphs.length === 0) first.push(xml);
    else e.before(el(0), xml);
  };

  // A line that theirs split has the end of its words in a new line, and one that it joined to the next has the words of
  // that: where now wrote in those words, the line stays as now has it, once.
  const words = (k: number): string => wordsAt(base, k).trim();
  const [stays, skipped] = [new Set<ParaPair>(), new Set<number>()];
  const wrote = (a: number, from: number): boolean => (own.get(a)?.regions ?? []).some((r) => r.to >= from);
  for (const k of t.pairs) {
    const last = k.regions.at(-1);
    if (last === undefined) continue;
    const [cutOff, end] = [wordsAt(base, k.a).slice(last.from, last.to).trim(), wordsAt(base, k.a).length];
    const isSplit = cutOff !== "" && last.text.trim() === "" && last.to >= end && t.added.includes(k.b + 1) && wordsAt(theirs, k.b + 1).trim() === cutOff;
    if (isSplit && wrote(k.a, last.from)) {
      const act = acts.pair(k, "text");
      if (act === null || m.clash(act, at(nowOf(k.a) ?? 0))) continue;
      stays.add(k);
      skipped.add(k.b + 1);
    }
    const next = k.a + 1;
    if (t.gone.includes(next) && last.text.trim() === words(next) && last.from >= end && words(next) !== "" && wrote(next, 0)) {
      const act = acts.pair(k, "text");
      if (act === null || m.clash(act, at(nowOf(next) ?? 0))) continue;
      stays.add(k);
      kept.add(next);
    }
  }
  for (const k of t.pairs) {
    if (stays.has(k)) continue;
    const [text, format] = [k.regions.length > 0 ? acts.pair(k, "text") : null, k.props.length + k.looks.length > 0 ? acts.pair(k, "format") : null];
    if (text === null && format === null) continue;
    const to = nowOf(k.a);
    if (to === null) {
      // Now took out what theirs wrote in, or has the line as theirs wrote it, as when this join was made before.
      const act = text ?? format;
      if (text !== null && wordsAt(theirs, k.b).trim() !== "" && (n?.added ?? []).some((x) => wordsAt(now, x) === wordsAt(theirs, k.b))) continue;
      if (act !== null && m.clash(act, null, text !== null && wroteInLine(k) ? "theirs" : null)) put(k.b, paragraphOf(m, theirs, now, k.b, null));
      continue;
    }
    // Now has the line that theirs made of this one beside it: this one has given way to it.
    const isBeside = text !== null && wordsAt(theirs, k.b).trim() !== "" && (own.get(k.a)?.regions.length ?? 0) === 0 && (n?.added ?? []).some((x) => wordsAt(now, x) === wordsAt(theirs, k.b));
    if (isBeside) {
      e.cut(el(to));
      left--;
      cut.add(k.a);
      continue;
    }
    const xml = mergedParagraph(m, k, own.get(k.a) ?? null, base, theirs, now, { text, format }, at(to));
    if (xml !== null) e.replace(el(to), xml);
  }
  for (const a of t.gone) {
    if (kept.has(a)) continue;
    const [act, to] = [acts.gone(a), nowOf(a)];
    if (act === null || to === null) continue;
    const k = own.get(a);
    if (k !== undefined && k.regions.length + k.looks.length + k.props.length > 0 && !m.clash(act, at(to), wroteInLine(k) ? "now" : null)) continue;
    if (left > 1) e.cut(el(to));
    else e.replace(el(to), "<a:p/>");
    left--;
    cut.add(a);
  }
  // Lines that now put in by itself, each by its words and, where it has none, by the line before it.
  // The line before is one that all three have.
  const inTheirs = new Set(t.pairs.map((k) => k.a));
  const ownBehind = new Map((n?.pairs ?? []).flatMap((k): [number, number][] => (inTheirs.has(k.a) ? [[k.b, k.a]] : [])));
  const behindTheirs = new Map(t.pairs.flatMap((k): [number, number][] => (nowOf(k.a) === null ? [] : [[k.b, k.a]])));
  const lineBefore = (k: number, baseOf: ReadonlyMap<number, number>): number => {
    let before = k - 1;
    while (before >= 0 && !baseOf.has(before)) before--;
    return baseOf.get(before) ?? -1;
  };
  const said = (x: BodyAt, k: number, baseOf: ReadonlyMap<number, number>): string => (wordsAt(x, k).trim() === "" ? `\u0000${lineBefore(k, baseOf)}` : wordsAt(x, k));
  const added = (n?.added ?? []).map((k) => said(now, k, ownBehind));
  // What theirs moved and what it put in goes to its place in the order it has there.
  const placed: { readonly b: number; readonly set: () => void }[] = [];
  const [orderT, orderN] = [t.pairs, n?.pairs ?? t.pairs.map((k) => ({ a: k.a, b: k.a }))].map((ks) => orderIn(ks.map((k) => [k.a, k.b] as const))) as [number[], number[]];
  for (const k of t.pairs) {
    if (!k.moved || isInPlace(k.a, orderT, orderN)) continue;
    const [act, to] = [acts.pair(k, "moved"), nowOf(k.a)];
    if (act === null || to === null || (own.get(k.a)?.moved === true && !m.clash(act, at(to)))) continue;
    cut.add(k.a);
    const xml = e.cut(el(to));
    placed.push({ b: k.b, set: () => put(k.b, xml) });
  }
  for (const b of t.added) {
    if (skipped.has(b)) continue;
    const act = acts.added(b);
    if (act === null) continue;
    // Both put in the same words: they stand there already.
    const there = added.indexOf(said(theirs, b, behindTheirs));
    if (there >= 0) {
      added.splice(there, 1);
      continue;
    }
    // A line that came over before and that theirs wrote on in: it is that line.
    const begun = (n?.added ?? []).find((k) => wordsAt(now, k).trim() !== "" && wordsAt(theirs, b) !== wordsAt(now, k) && wordsAt(theirs, b).startsWith(wordsAt(now, k)) && lineBefore(k, ownBehind) === lineBefore(b, behindTheirs));
    if (begun !== undefined) {
      e.replace(el(begun), paragraphOf(m, theirs, now, b, null));
      continue;
    }
    const near = [...Array(b).keys()].reverse().find((k) => back.has(k)) ?? t.pairs.find((k) => k.b > b)?.b;
    const of = near === undefined ? null : nowOf(back.get(near) ?? -1);
    placed.push({ b, set: () => put(b, paragraphOf(m, theirs, now, b, near === undefined || of === null ? null : [near, of])) });
  }
  for (const p of placed.sort((x, y) => x.b - y.b)) p.set();
  const stands = new Map<number, number>();
  const gone = new Set([...cut].map(nowOf));
  const theirsOf = new Map(
    t.pairs.flatMap((k) => {
      const to = nowOf(k.a);
      return to === null ? [] : [[to, k.b] as const];
    }),
  );
  let count = 0;
  for (let k = -1; k < now.body.paragraphs.length; k++) {
    if (k >= 0 && !gone.has(k)) {
      const b = theirsOf.get(k);
      if (b !== undefined) stands.set(b, count);
      count++;
    }
    for (const o of order) if (o.behind === k) stands.set(o.theirs, count++);
  }
  if (first.length === 0) return stands;
  const t_ = now.side.tokens(now.part);
  const holder = now.body.src.token;
  if (!tagName(t_, holder).endsWith(":tc")) {
    e.append(holder, first.join(""));
    return stands;
  }
  const body = `<a:txBody><a:bodyPr/><a:lstStyle/>${first.join("")}</a:txBody>`;
  const pr = childElements(t_, holder)[0];
  if (pr === undefined) e.append(holder, body);
  else e.before(pr, body);
  return stands;
}

/** The element's text in the deck it is of. */
export function sourceOf(x: Pick<BodyAt, "side" | "part">, el: number): string {
  const t = x.side.tokens(x.part);
  const { from, to } = elementRange(t, el);
  return t.source.slice(from, to);
}
