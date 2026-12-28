// A text body of theirs brought onto now's: paragraphs both have merged, those theirs put in set behind the one they
// stand behind there, those it took out taken out, those it moved moved.
import type { Act, Place } from "../deck-compare/acts.ts";
import type { BodyAt, BodyDiff, ParaPair } from "../deck-compare/text.ts";
import { looksOf, paraProperties, rowOf, runProperties } from "../deck-compare/text.ts";
import { wordRegions } from "../ops/diff.ts";
import { plainText } from "../pieces/text.ts";
import { A, kid } from "../pml/xml.ts";
import { childElements, elementRange, tagName } from "../xml/access.ts";
import { escapeText } from "../xml/escape.ts";
import { PARA, RUN } from "../deck-compare/stated.ts";
import { childNamed, elAt, isBare, withKeys, writeEl, type PartEdit } from "./edit.ts";
import { behindOwn, isInPlace, orderIn, type Merge } from "./merge.ts";
import { wroteInLine, wroteInPieces } from "./wrote.ts";
import { keysOf, mergedParagraphs, wantedKeys, type RowDiff, type Rows } from "./words.ts";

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

/** The paragraphs of the base that lines cut or joined by either side go through, and those they are in the others. */
interface Group {
  readonly base: readonly number[];
  readonly theirs: readonly number[];
  readonly now: readonly number[];
}
const isRow = (some: readonly number[]): boolean => some.length > 0 && some.every((x, k) => k === 0 || x === (some[k - 1] ?? 0) + 1);
const isTouched = (k: ParaPair): boolean => k.regions.length + k.looks.length + k.props.length > 0;

/** The groups that both sides worked on: what one side alone did there comes over line by line. */
function groupsOf(t: BodyDiff, n: BodyDiff | null): Group[] {
  if (n === null || t.cuts.length + n.cuts.length === 0) return [];
  const spans: number[][] = [];
  for (const { a } of [...t.cuts, ...n.cuts].sort((x, y) => (x.a[0] ?? 0) - (y.a[0] ?? 0))) {
    const last = spans.at(-1);
    if (last !== undefined && a.some((x) => last.includes(x))) last.push(...a.filter((x) => !last.includes(x)));
    else spans.push([...a]);
  }
  const inOther = (d: BodyDiff, base: readonly number[]): { readonly some: readonly number[]; readonly touched: boolean } | null => {
    const [pairs, cuts] = [d.pairs.filter((k) => base.includes(k.a)), d.cuts.filter((c) => c.a.some((x) => base.includes(x)))];
    const some = [...new Set([...pairs.map((k) => k.b), ...cuts.flatMap((c) => c.b)])].sort((x, y) => x - y);
    // A line that is gone from a side is no words of its row.
    const isGone = base.some((x) => d.gone.includes(x));
    const inOrder = [...pairs].sort((x, y) => x.a - y.a).every((k, i, all) => i === 0 || k.b >= (all[i - 1]?.b ?? 0));
    return isRow(some) && inOrder ? { some, touched: isGone || cuts.length > 0 || pairs.some(isTouched) } : null;
  };
  return spans.flatMap((base): Group[] => {
    const [theirs, now] = [inOther(t, base), inOther(n, base)];
    return isRow(base) && theirs?.touched === true && now?.touched === true ? [{ base, theirs: theirs.some, now: now.some }] : [];
  });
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
  const cut = new Set<number>();
  /** The paragraphs of theirs set in, each behind one of now, -1 the first. */
  const order: { readonly behind: number; readonly theirs: number }[] = [];
  /** The paragraphs of a body that has none, as a cell nobody wrote in. */
  const first: string[] = [];
  // A piece of a line that either cut is no line put in, though it reads like one.
  const pieces = (d: BodyDiff | null): Set<number> => new Set((d?.cuts ?? []).flatMap((c) => c.b.slice(1)));
  const [cutT, cutN] = [pieces(t), pieces(n)];
  /** Where a paragraph of theirs goes: behind the nearest one before it there that now has too. */
  const put = (theirsAt: number, xml: string): void => {
    let behind = -1;
    for (let k = theirsAt - 1; k >= 0; k--) {
      const a = back.get(k);
      const to = a === undefined || cut.has(a) ? null : nowOf(a);
      if (a !== undefined && to !== null) {
        // The rest of a line that theirs cut stands right behind it, before what now put in there.
        behind = cutT.has(theirsAt) ? to : behindOwn(a, to, n);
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

  /** Lines of either side that a group has, which are done with it. */
  const [ofTheirs, ofBase, ofNow] = [new Set<number>(), new Set<number>(), new Set<number>()];
  /** By the first paragraph of now of a group, how many it is now, and which of theirs those are. */
  const grouped = new Map<number, { readonly count: number; readonly theirs: readonly number[]; readonly now: readonly number[] }>();
  /** Pieces of now that went with the line they are of. */
  const goneOf: number[] = [];
  /** The lines of now that a line of the base is there: its pieces, where it was cut. */
  const piecesOf = (a: number): readonly number[] => n?.cuts.find((c) => c.a.length === 1 && c.a[0] === a)?.b ?? [];
  const done = (...some: readonly (readonly [Set<number>, readonly number[]])[]): void => {
    for (const [set, ks] of some) for (const k of ks) set.add(k);
  };
  // A line that one side cut and the other took out comes or goes with all its pieces.
  for (const { a, b } of t.cuts) {
    if (!a.every((x) => nowOf(x) === null) || (n?.cuts ?? []).some((c) => c.a.some((x) => a.includes(x)))) continue;
    const asked = [...t.pairs.filter((k) => a.includes(k.a)).map((k) => acts.pair(k, "text")), ...b.map((x) => (back.has(x) ? null : acts.added(x))), ...a.map((x) => (t.gone.includes(x) ? acts.gone(x) : null))].filter((x) => x !== null);
    // Now may have them, as when this join was made before.
    const isThere = b.every((x) => (n?.added ?? []).some((z) => wordsAt(now, z) === wordsAt(theirs, x)));
    const wrote = wroteInPieces(a.map((x) => wordsAt(base, x)), b.map((x) => wordsAt(theirs, x)));
    done([ofTheirs, b], [ofBase, a]);
    if (!isThere && asked.length > 0 && asked.map((act) => m.clash(act, null, wrote ? "theirs" : null)).includes(true)) for (const x of b) put(x, paragraphOf(m, theirs, now, x, null));
  }
  for (const a of t.gone) {
    const [act, pieces] = [acts.gone(a), piecesOf(a)];
    if (act === null || pieces.length === 0 || t.cuts.some((c) => c.a.includes(a))) continue;
    const wrote = wroteInPieces([wordsAt(base, a)], pieces.map((x) => wordsAt(now, x)));
    done([ofBase, [a]], [ofNow, pieces]);
    if (!m.clash(act, at(pieces[0] ?? 0), wrote ? "now" : null, { more: pieces.slice(1).map(at) })) continue;
    for (const x of pieces) {
      if (left > 1) e.cut(el(x));
      else e.replace(el(x), "<a:p/>");
      left--;
    }
    cut.add(a);
    goneOf.push(...pieces);
  }
  for (const g of groupsOf(t, n)) {
    if (g.base.some((x) => ofBase.has(x))) continue;
    const [pairsT, pairsN] = [t.pairs.filter((k) => g.base.includes(k.a)), (n?.pairs ?? []).filter((k) => g.base.includes(k.a))];
    const texts = [
      ...pairsT.filter((k) => k.regions.length > 0).map((k) => ({ act: acts.pair(k, "text"), base: k.a, theirs: k.b })),
      ...t.gone.filter((a) => g.base.includes(a)).map((a) => ({ act: acts.gone(a), base: a, theirs: null })),
      ...t.added.filter((b) => g.theirs.includes(b)).map((b) => ({ act: acts.added(b), base: null, theirs: b })),
    ].flatMap(({ act, ...x }) => (act === null ? [] : [{ act, ...x }]));
    // Some of the changes alone are done line by line.
    if (texts.length < pairsT.filter((k) => k.regions.length > 0).length + t.gone.filter((a) => g.base.includes(a)).length + t.added.filter((b) => g.theirs.includes(b)).length) continue;
    const [rowB, rowT, rowN] = [rowOf(base, g.base), rowOf(theirs, g.theirs), rowOf(now, g.now)];
    const between = (row: typeof rowT): RowDiff => {
      const regions = wordRegions(rowB.text, 0, row.text, true);
      return { regions, looks: looksOf(m.rule, rowB, row, regions).filter((l) => m.rule.isChange(l)) };
    };
    const props: Rows["props"] = new Map(
      pairsT.flatMap((k) => {
        const mine = pairsN.find((x) => x.a === k.a);
        if (mine === undefined) return [];
        const keys = wantedKeys(m, acts.pair(k, "format"), k.props, mine.props, at(mine.b));
        return [mine.b, ...piecesOf(k.a).slice(1)].map((z) => [z, { theirs: k.b, keys }] as const);
      }),
    );
    const look = (a: number): Act | null => acts.pair(pairsT.find((k) => k.a === a) ?? (pairsT[0] as ParaPair), "format");
    const made = mergedParagraphs(m, { base: rowB, theirs: rowT, now: rowN, did: between(rowT), own: between(rowN), texts, props, look, at });
    if (made !== null) {
      e.replace(el(g.now[0] ?? 0), made.join(""));
      for (const z of g.now.slice(1)) e.cut(el(z));
    }
    const count = made?.length ?? g.now.length;
    grouped.set(g.now[0] ?? 0, { count, theirs: g.theirs, now: g.now });
    left += count - g.now.length - t.added.filter((b) => g.theirs.includes(b)).length;
    done([ofTheirs, g.theirs], [ofBase, g.base], [ofNow, g.now]);
  }

  for (const k of t.pairs) {
    if (ofBase.has(k.a)) continue;
    const [text, format] = [k.regions.length > 0 ? acts.pair(k, "text") : null, k.props.length + k.looks.length > 0 ? acts.pair(k, "format") : null];
    if (text === null && format === null) continue;
    if (text !== null && wordsAt(base, k.a).trim() === "" && m.carried.line(wordsAt(theirs, k.b)) === "now's") {
      m.lost(text);
      continue;
    }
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
    const mine = own.get(k.a);
    const made = mergedParagraphs(m, {
      base: rowOf(base, [k.a]),
      theirs: rowOf(theirs, [k.b]),
      now: rowOf(now, [to]),
      did: k,
      own: mine ?? { regions: [], looks: [] },
      texts: text === null ? [] : [{ act: text, base: k.a, theirs: k.b }],
      props: new Map([[to, { theirs: k.b, keys: wantedKeys(m, format, k.props, mine?.props ?? [], at(to)) }]]),
      look: () => format,
      at,
    });
    if (made !== null) e.replace(el(to), made.join(""));
  }
  for (const a of t.gone) {
    if (ofBase.has(a)) continue;
    const [act, to] = [acts.gone(a), nowOf(a)];
    // Now carried it to another box, where it stays.
    if (act !== null && to === null && m.carried.line(wordsAt(base, a)) === "taken out of theirs") m.lost(act);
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
  const added = (n?.added ?? []).filter((k) => !ofNow.has(k) && !cutN.has(k)).map((k) => said(now, k, ownBehind));
  // What theirs moved and what it put in goes to its place in the order it has there.
  const placed: { readonly b: number; readonly set: () => void }[] = [];
  const [orderT, orderN] = [t.pairs, n?.pairs ?? t.pairs.map((k) => ({ a: k.a, b: k.a }))].map((ks) => orderIn(ks.map((k) => [k.a, k.b] as const))) as [number[], number[]];
  for (const k of t.pairs) {
    if (!k.moved || isInPlace(k.a, orderT, orderN)) continue;
    const [act, to] = [acts.pair(k, "moved"), nowOf(k.a)];
    if (act === null || to === null || (own.get(k.a)?.moved === true && !m.clash(act, at(to)))) continue;
    cut.add(k.a);
    // A line that now cut goes there in all its pieces.
    const all = [to, ...(ofBase.has(k.a) ? [] : piecesOf(k.a).slice(1))];
    goneOf.push(...all.slice(1));
    const xml = all.map((x) => e.cut(el(x))).join("");
    placed.push({ b: k.b, set: () => put(k.b, xml) });
  }
  for (const b of t.added) {
    if (ofTheirs.has(b)) continue;
    const act = acts.added(b);
    if (act === null) continue;
    // Both put in the same words: they stand there already.
    if (cutT.has(b)) {
      const line = t.cuts.find((c) => c.b.includes(b))?.a ?? [];
      if ((n?.cuts ?? []).some((c) => c.a.some((a) => line.includes(a)) && c.b.some((z) => wordsAt(now, z) === wordsAt(theirs, b)))) continue;
    }
    const there = cutT.has(b) ? -1 : added.indexOf(said(theirs, b, behindTheirs));
    if (there >= 0) {
      added.splice(there, 1);
      continue;
    }
    // A line from another box that now has elsewhere by itself, or with other words, stands there; one that now took out is asked.
    const whose = m.carried.line(wordsAt(theirs, b));
    if (whose === "now's") m.lost(act);
    if (whose === "now's" || (whose === "theirs'" && !m.clash(act, null))) continue;
    const near = [...Array(b).keys()].reverse().find((k) => back.has(k)) ?? t.pairs.find((k) => k.b > b)?.b;
    const of = near === undefined ? null : nowOf(back.get(near) ?? -1);
    placed.push({ b, set: () => put(b, paragraphOf(m, theirs, now, b, near === undefined || of === null ? null : [near, of])) });
  }
  for (const p of placed.sort((x, y) => x.b - y.b)) p.set();
  const stands = new Map<number, number>();
  const gone = new Set([...[...cut].map(nowOf), ...goneOf]);
  const inGroup = new Set([...grouped.values()].flatMap((g) => g.now.slice(1)));
  const theirsOf = new Map(
    t.pairs.flatMap((k) => {
      const to = nowOf(k.a);
      return to === null ? [] : [[to, k.b] as const];
    }),
  );
  let count = 0;
  for (let k = -1; k < now.body.paragraphs.length; k++) {
    const group = grouped.get(k);
    if (group !== undefined && !gone.has(k)) {
      for (const [i, b] of group.theirs.entries()) stands.set(b, count + Math.min(i, group.count - 1));
      count += group.count;
    } else if (k >= 0 && !gone.has(k) && !inGroup.has(k)) {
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
