// One paragraph in three versions made one: what `theirs` did to its words, to their looks, to the tracked changes and
// links they stand in, and to the paragraph's own look, put onto `now`'s, whose every other run stays as it is.
import type { TurnStamp } from "@agentic-office/types";
import type { PartName } from "@agentic-office/types";
import { atomsOf, paraOf, rangeMark, type Atom, type Para, type Rev, type Run, type Wrap } from "../bring/atoms.ts";
import { Writer } from "../bring/emit.ts";
import { keyOf as lookKey, turnsOf, type Look, type Turn } from "../compare/look.ts";
import type { Named } from "../wml/index.ts";
import type { Carrying } from "./carry.ts";
import { knownControls, nameIn, olderAs, olderNames, openedAs, placeIn, wholeAt, type Control, type Known } from "./controls.ts";
import { decidedIn, elementsOf, outright, patched, propsIn, withProp, wrapped, type Prop } from "./props.ts";
import { boxesOf, cutAlike, diffOf, ENDS, isMixed, isSoft, planOf, threeOf, revsKey, revsOf, revsRound, rowOf, rowsOf, stateOf, type Diff, type Row, type Token } from "./words.ts";

/** A paragraph of one version: its element, the looks of its runs, and what its objects are. */
export interface Version {
  readonly n: Named;
  readonly el: number;
  /** The control round the paragraph, where another version has it in the paragraph, as some programs write it. */
  readonly round?: Wrap;
  /** The paragraphs of a group, this one first: one that a side cut in two, or two that it made one. */
  readonly group?: readonly number[];
  readonly part: PartName;
  /** The look of a run by its element. */
  readonly look: (run: number) => Look;
  readonly own: Look;
  /** The look of a paragraph of its group. */
  readonly ownOf: (el: number) => Look;
  /** The names of the properties that a paragraph of its group says though its style gives them. */
  readonly twice: (el: number) => ReadonlySet<string>;
  /** By paragraph of its group, the one of `base` that it is; one that is none of them is new. */
  readonly was: ReadonlyMap<number, number>;
  /** The look of words of a character style, and of the paragraph, that set nothing themselves: in a style, or its own. */
  readonly plain: (pStyle: string | null, rStyle: string | null) => Look;
  /** What an object looks like beside that: its size, what is cut off it, how it is turned, its words for the blind. */
  readonly shape: (xml: string, anew: boolean) => string;
  /** What an object is, so that another picture reads otherwise. */
  readonly object: (xml: string, key: string) => string;
  /** A comment's or a bookmark's mark as all three versions call it; null for one that only this one has. */
  readonly mark: (a: Extract<Atom, { k: "mark" }>) => string | null;
  /** A content control by its element. */
  readonly control: (el: number) => Control;
  /** The marks of moves beside it, between it and another paragraph. */
  readonly loose: { readonly before: readonly number[]; readonly after: readonly number[] };
  /** Whether a move of this name, author and day waits in the part. */
  readonly hasMove: (name: string) => boolean;
}
export interface Asking {
  readonly prefer: "now" | "theirs";
  /** Whose tracked changes what `theirs` did directly becomes; null: it is written as it is. */
  readonly stamp: TurnStamp | null;
  /** A program did this to every line, and no person to this one. */
  readonly habit: (t: Turn) => boolean;
  readonly anew: boolean;
  /** The revisions asked for alone, by their w:id in `base` or in `theirs`; null: everything. */
  readonly only: ReadonlySet<string> | null;
  /** The comments that `theirs` set on other words of their line, as `base` calls them, asked for by themselves. */
  readonly shifted: ReadonlySet<string>;
  /** A text box of `now` as markup, with what that of `theirs` has otherwise than that of `base` in its paragraphs. */
  readonly box: (base: number, theirs: number, now: number) => string;
  /** By their names, the numbers in `now` of the bookmarks that stand in another line there and come with their words. */
  readonly comes?: ReadonlyMap<string, string>;
  /** The names of those that go with their words to another line. */
  readonly goes?: ReadonlySet<string>;
  /** The line of `now` that a new one of `theirs`, by its element, looks like, as it does like that one there; null for none. */
  readonly beside?: (el: number) => number | null;
  /** The change that waits at the paragraph's end in `theirs` is of another one's end in `now`. */
  readonly endStays?: boolean;
}
export interface MergedParagraph {
  /** The paragraph as `now` holds it then; null where nothing of it changes. */
  readonly xml: string | null;
  /** The opening of the control round it, where that says otherwise now. */
  readonly round?: string;
  readonly clash: boolean;
  /** Whose words stand in its clashes, where it is one side's in all of them; null where nothing tells but the caller. */
  readonly stands: "theirs" | "now" | null;
  /** What of it Word keeps no tracked change of. */
  readonly untracked: readonly string[];
  /** Of a group, the lines that `xml` holds, none of which has the end of a section. */
  readonly lines?: readonly MergedLine[];
}
/** A line made of a group's: its markup, and the paragraphs of the two sides that something in it is of. */
export interface MergedLine {
  readonly xml: string;
  readonly theirs: readonly number[];
  readonly now: readonly number[];
}

/** The properties of a line; `isDecided`: a tracked change of them was, so that this is none. */
interface LineLook {
  readonly pPr: string;
  readonly isDecided: boolean;
}

export const DECIDED = "what was decided of a tracked change";
const runEl = (r: Run): number => Number(r.key.slice(r.key.indexOf(":") + 1));
const boxKey = (a: Atom): string => boxesOf(a).map((w) => w.name).join("|");
const NO_LOOK: Look = new Map();

/** `base` null: a line that both sides put in, each its own way. */
export function mergedParagraph(base: Version | null, theirs: Version, now: Version, carry: Carrying, ask: Asking): MergedParagraph {
  const read = (v: Version, side: string) => (v.group ?? [v.el]).map((el, k, all) => ({ atoms: side === "t" ? withLoose(v, atomsOf(v.n, el, side), k === 0, k === all.length - 1) : atomsOf(v.n, el, side), end: { k: "split" as const, p: paraOf(v.n, el), chain: [] } }));
  const inside = (v: Version, some: ReturnType<typeof read>): ReturnType<typeof read> => {
    const { round } = v;
    return round === undefined ? some : some.map((p) => ({ ...p, atoms: p.atoms.map((a) => ({ ...a, chain: [round, ...a.chain] })) }));
  };
  const [rb, rt, rn] = [base === null ? [] : inside(base, read(base, "b")), inside(theirs, read(theirs, "t")), inside(now, read(now, "n"))];
  const [kn, kt, kb] = knownControls(([["b", base, rb], ["t", theirs, rt], ["n", now, rn]] as const).flatMap(([side, v, some]) => (v === null ? [] : [{ side, atoms: some.flatMap((p) => p.atoms), control: v.control }]))).reverse() as [Known, Known, Known | undefined];
  const names = olderNames((base === null ? [rt, rn] : [rb, rt, rn]).map((some) => some.flatMap((p) => p.atoms)));
  const isBox = (a: Atom): boolean => a.k === "item" && a.xml.includes("<w:txbxContent");
  // As many text boxes in each are the same ones, whatever stands in them.
  const boxed = new Set((base === null ? [rt, rn] : [rb, rt, rn]).map((some) => some.reduce((sum, p) => sum + p.atoms.filter(isBox).length, 0))).size === 1;
  const row = (v: Version, some: ReturnType<typeof read>, known: Known) =>
    rowsOf(
      some,
      (a) => (boxed && isBox(a) ? { key: "⟦text box⟧", field: { value: v.object(a.xml, a.key), untracked: null, wrap: null, box: a.at } } : v.object(a.xml, a.key)),
      (a) => wholeAt(a, known),
      names,
      (a) => placeIn(a, known),
    );
  const [B, T, N] = cutAlike([base === null || kb === undefined ? { tokens: [], tail: [] } : row(base, rb, kb), row(theirs, rt, kt), row(now, rn, kn)]) as [Row, Row, Row];
  const three = threeOf(B.tokens, T.tokens, N.tokens);
  const { toTheirs, toNow } = three;
  const { only, prefer, stamp } = ask;
  const revised = (some: readonly Token[], from: number, to: number): boolean =>
    only === null || some.slice(from, to).some((t) => t.atoms.some((a) => revsOf(a).some((w) => only.has(w.rev?.id ?? ""))));
  const inBase = new Map<number, number>();
  toNow.at.forEach((k, i) => void (k >= 0 && inBase.set(k, i)));
  /** Whether `now` struck a word of `base`, or decided a change that it stands in: one that waits there reads as it did. */
  const turned = (k: number): boolean => {
    const [b, n] = [B.tokens[inBase.get(k) ?? -1], N.tokens[k]];
    if (b === undefined || n === undefined) return false;
    const [was, is] = [b, n].map((t) => (t.atoms[0] === undefined ? [] : revsRound(t, t.atoms[0]))) as [readonly Wrap[], readonly Wrap[]];
    const waits = is.length > was.length && is.every((w) => w.rev?.kind === "ins" || w.rev?.kind === "moveTo");
    return (stateOf(b) !== stateOf(n) && !waits) || b.field?.value !== n.field?.value;
  };
  /** Whether what `theirs` did to a field of `base` is asked for. */
  const fills = (b: Token, t: Token): boolean => b.field?.value !== t.field?.value && b.field?.box === undefined && (only === null || [...b.atoms, ...t.atoms].some((a) => revsOf(a).some((w) => only.has(w.rev?.id ?? ""))));
  /** Whether `theirs` decided a change that a word of `base` stands in, and the word stays, or gave a field another value. */
  const decided = (i: number): boolean => {
    const [p, q] = [B.tokens[i], T.tokens[toTheirs.at[i] ?? -1]];
    const [b, t] = [p?.atoms[0], q?.atoms[0]];
    if (p !== undefined && q !== undefined && fills(p, q)) return true;
    if (b === undefined || t === undefined || (only !== null && !revsOf(b).some((w) => only.has(w.rev?.id ?? "")))) return false;
    return revsOf(t).length < revsOf(b).length;
  };
  /** Whether a word waits struck in `theirs` that `base` has standing. */
  const strikesIn = (t: Token | undefined): boolean => t !== undefined && t.atoms[0] !== undefined && revsRound(t, t.atoms[0]).some((w) => w.rev?.kind === "del" || w.rev?.kind === "moveFrom");
  const ofBase = new Map([...toTheirs.at].flatMap((j, i) => (j < 0 ? [] : [[j, i] as const])));
  const struckNew = (j: number): boolean => strikesIn(T.tokens[j]) && !strikesIn(B.tokens[ofBase.get(j) ?? -1]);
  const plan = planOf(three, { theirs: T.tokens, now: N.tokens }, ask.prefer, (e) => revised(B.tokens, e.from, e.to) || revised(T.tokens, e.a, e.b), turned, decided, stamp !== null, struckNew);
  // Words written in a line that `theirs` struck whole, pending: they stand, and whoever decides that sees it.
  const strikes = (v: Version): boolean => paraOf(v.n, v.el).mark?.kind === "del";
  let clash = plan.clashes.length > 0 || (base !== null && toNow.edits.length > 0 && strikes(theirs) && !strikes(base) && !strikes(now));
  const met = [...plan.clashes];
  let changed = plan.gone.size > 0 || plan.put.size > 0;
  const untracked = new Set<string>();

  const dress = new Dress(theirs, now, carry, ask);
  const { boxes } = dress;
  // A control is the one of `now` though none of its words is left.
  const controls = new Map(rn.flatMap((p) => p.atoms.flatMap((a) => boxesOf(a).flatMap((w, d, all) => (w.name === "w:sdt" ? [[nameIn(kn, w), all.slice(0, d + 1)] as const] : [])))));
  if (controls.size > 0)
    for (const a of rt.flatMap((p) => p.atoms))
      boxesOf(a).forEach((w, d, all) => {
        const mine = w.name === "w:sdt" ? controls.get(nameIn(kt, w)) : undefined;
        // With the link round it, where it stands in one in both.
        if (mine !== undefined) for (let k = d, m = mine.length - 1; k >= 0 && m >= 0 && all[k]?.name === mine[m]?.name; k--, m--) boxes.set((all[k] as Wrap).key, mine[m] as Wrap);
      });
  /** Controls of `now` that open otherwise, by their keys. */
  const reopened = new Map<string, Wrap>();
  /** Objects of `now` that `theirs` changed the words of: Word tracks no change of one, so it changes where it stands. */
  const objects = new Map<number, number>();
  if (stamp !== null)
    for (const e of toTheirs.edits) {
      const mine = toNow.edits.find((n) => n.from === e.from && n.to === e.to && n.b - n.a === 1);
      const k = mine === undefined ? (toNow.at[e.from] ?? -1) : mine.a;
      const [p, q] = [B.tokens[e.from], T.tokens[e.a]];
      if (e.to - e.from !== 1 || e.b - e.a !== 1 || k < 0 || !plan.gone.has(k) || p === undefined || q === undefined) continue;
      if (![p, q].every((t) => t.key.startsWith("⟦") && t.atoms.length === 1 && t.atoms[0]?.k === "item" && t.atoms[0].xml.startsWith("<"))) continue;
      objects.set(k, e.a);
    }
  const isGroup = base !== null && [base, theirs, now].some((v) => v.group !== undefined);
  const [parasB, parasT, parasN] = [base, theirs, now].map((v) => (v === null ? [] : (v.group ?? [v.el]).map((el) => paraOf(v.n, el)))) as [Para[], Para[], Para[]];
  /** The paragraph that each token of a version stands in, or ends. */
  const placesIn = (row: Row): number[] => {
    let k = 0;
    return row.tokens.map((t) => (t.key === ENDS ? k++ : k));
  };
  const [lineB, lineT, lineN] = [placesIn(B), placesIn(T), placesIn(N)];
  /** Which line of `base` one of a side is; -1 for a new one. */
  const wasOf = (v: Version, own: readonly Para[], k: number): number => (!isGroup ? 0 : parasB.findIndex((p) => p.at === v.was.get(own[k]?.at ?? -1)));
  const [wasT, wasN] = [parasT.map((_, k) => wasOf(theirs, parasT, k)), parasN.map((_, k) => wasOf(now, parasN, k))];
  const markOf = (x: string): string => propsIn(x).find((q) => q.name === "w:rPr")?.xml ?? "";
  /** The end of a section is put into its line by the caller, who has all lines of the group. */
  const plainOf = (pPr: string): string => (isGroup ? wrapped("pPr", propsIn(pPr).filter((q) => q.name !== "w:sectPr"), pPr) : pPr);
  /** The properties of a line that all three have: those that `now` gives it, with what `theirs` did to them. */
  const merged = (pb: Para, pt: Para, pn: Para, words: readonly Token[]): LineLook => {
    let pPr = plainOf(pn.pPr);
    if (base === null) return { pPr, isDecided: false };
    /** Tracked changes of the paragraph's look, and of its mark's, that `theirs` made or decided. */
    const [ownDecided, markDecided] = [decidedIn(pb.pPr, pt.pPr, only), decidedIn(markOf(pb.pPr), markOf(pt.pPr), only)];
    for (const kind of ["ins", "del", "moveFrom", "moveTo"]) markDecided.delete(`w:${kind}`);
    if (only === null || ownDecided.size > 0) {
      const turns = turnsOf(base.ownOf(pb.at), theirs.ownOf(pt.at)).filter((t) => !ask.habit(t));
      // Under another style, or out of a list, a line says itself what that gave it: it looks as before for that alone. And a list is another one though it counts alike.
      const isElsewhere = !ask.anew && turns.some((t) => t.name === "style" || t.name === "list level" || t.name === "numbers");
      const said = isElsewhere ? [...propsIn(pb.pPr), ...propsIn(pt.pPr)].map((q) => q.name).filter((name) => !/^w:(?:rPr|sectPr|pPrChange)$/u.test(name)) : ask.anew ? [] : ["w:numPr"];
      const p = patched("pPr", { base: pb.pPr, theirs: pt.pPr, now: pPr }, new Set([...elementsOf("pPr", turns), ...said, ...ownDecided]), ask.prefer, dress.mapped);
      if (p.clash) clash = true;
      let xml = p.xml;
      if (!p.clash) xml = outright("pPr", xml, turns, now.plain(styleIn(xml), null));
      // The mark of a paragraph with no words gives it its height; one whose words wait struck has them still.
      const size = words.some(strikesIn) ? [] : turns.filter((t) => t.name === "size" && t.now !== null);
      if (size.length > 0) {
        const m = patched("rPr", { base: markOf(pb.pPr), theirs: markOf(pt.pPr), now: markOf(xml) }, elementsOf("rPr", size), ask.prefer, dress.mapped);
        const rPr = outright("rPr", m.xml, size, now.plain(styleIn(xml), null));
        if (rPr !== markOf(xml)) xml = rPr === "" ? wrapped("pPr", propsIn(xml).filter((q) => q.name !== "w:rPr"), xml) : withProp("pPr", xml, { name: "w:rPr", xml: rPr });
      }
      pPr = xml;
    }
    // The end of a line has a look of its own, which counts for the height of its last row.
    if (markDecided.size > 0 || (only === null && stamp === null && !ask.anew)) {
      const [x, y] = [markOf(pb.pPr), markOf(pt.pPr)];
      const all = [...propsIn(x), ...propsIn(y)].map((q) => q.name).filter((name) => !MARK.test(name));
      const m = patched("rPr", { base: x, theirs: y, now: markOf(pPr) }, new Set(all), ask.prefer, dress.mapped);
      if (m.clash) clash = true;
      if (m.changed) pPr = m.xml === "" ? wrapped("pPr", propsIn(pPr).filter((q) => q.name !== "w:rPr"), pPr) : withProp("pPr", pPr, { name: "w:rPr", xml: m.xml });
    }
    if (ownDecided.size + markDecided.size > 0) untracked.add(DECIDED);
    return { pPr, isDecided: ownDecided.size > 0 };
  };
  const besides = new Map<number, LineLook | null>();
  /** Those of the line beside a new one that it looks like in `theirs`: so it does in the file, whatever `now` did to that. Null where it has a look of its own. */
  const likeBeside = (t: number): LineLook | null => {
    const had = besides.get(t);
    if (had !== undefined) return had;
    const own = lookKey(theirs.ownOf(parasT[t]?.at ?? -1));
    const [above, below] = [Array.from({ length: t }, (_, k) => t - 1 - k), Array.from({ length: parasT.length - 1 - t }, (_, k) => t + 1 + k)];
    const k = [...above, ...below].find((o) => (wasT[o] ?? -1) >= 0 && lookKey(theirs.ownOf(parasT[o]?.at ?? -1)) === own);
    const there = k === undefined ? (ask.beside?.(parasT[t]?.at ?? -1) ?? null) : null;
    const pPr = k !== undefined ? lookOf(k).pPr : there === null ? null : plainOf(paraOf(now.n, there).pPr);
    const made = pPr === null ? null : { pPr: markedWith(wrapped("pPr", propsIn(pPr).filter((q) => q.name !== "w:pPrChange"), pPr), []), isDecided: false };
    besides.set(t, made);
    return made;
  };
  /** Those of a line that `theirs` made: they are its own, whatever the line it came out of has. */
  const broughtWhole = (pt: Para, pn: Para): LineLook => {
    const own = plainOf(pn.pPr);
    if (!ask.anew) {
      const twice = theirs.twice(pt.at);
      const its = plainOf(dress.mapped({ name: "w:pPr", xml: pt.pPr }));
      return { pPr: markedWith(wrapped("pPr", propsIn(its).filter((q) => !twice.has(q.name)), its), []), isDecided: false };
    }
    // What the program that wrote `theirs` puts into every line is none of its look.
    const turns = turnsOf(now.ownOf(pn.at), theirs.ownOf(pt.at)).filter((t) => !ask.habit(t));
    const p = patched("pPr", { base: own, theirs: pt.pPr, now: own }, elementsOf("pPr", turns), "theirs", dress.mapped);
    return { pPr: outright("pPr", p.xml, turns, now.plain(styleIn(p.xml), null)), isDecided: false };
  };
  const looks = new Map<number, LineLook>();
  /** The properties of a line of `theirs` in the file. */
  const lookOf = (t: number): LineLook => {
    const had = looks.get(t);
    if (had !== undefined) return had;
    const b = wasT[t] ?? -1;
    const j = lineT.findIndex((line, j) => line === t && kept.has(j));
    const [pt, pn] = [parasT[t] as Para, (parasN[b < 0 ? -1 : wasN.indexOf(b)] ?? parasN[lineN[kept.get(j) ?? -1] ?? parasN.length - 1]) as Para];
    const made = base !== null && b < 0 ? (likeBeside(t) ?? broughtWhole(pt, pn)) : merged(parasB[b] ?? pt, pt, pn, T.tokens.filter((_, k) => lineT[k] === t));
    looks.set(t, made);
    return made;
  };
  // By token of `theirs` that `now` has: that one, and the one it was in `base`.
  const kept = new Map<number, number>();
  const older = new Map<number, number>();
  B.tokens.forEach((_, i) => {
    const [j, k] = [toTheirs.at[i] ?? -1, toNow.at[i] ?? -1];
    if (j < 0 || k < 0) return;
    kept.set(j, k);
    older.set(j, i);
    const [t, n] = [T.tokens[j]?.atoms[0], N.tokens[k]?.atoms[0]];
    if (t === undefined || n === undefined || boxKey(t) !== boxKey(n)) return;
    const [bt, bn] = [boxesOf(t), boxesOf(n)];
    bt.forEach((w, d) => boxes.set(w.key, bn[d] as Wrap));
  });

  /** Whether all of a line's look is what `theirs` gives it: the program that wrote `theirs` puts something of its own into every line. */
  const isWhole = (t: number): boolean => base !== null && (wasT[t] ?? -1) < 0 && !ask.anew && likeBeside(t) === null;
  /** The words `theirs` put in, line by line. */
  const brought = (a: number, b: number): Atom[][] => {
    const out: Atom[][] = [];
    for (let from = a; from < b; ) {
      const line = lineT[from] ?? 0;
      let to = from + 1;
      while (to < b && lineT[to] === line) to++;
      dress.style = styleIn(lookOf(line).pPr);
      out.push(...(isWhole(line) ? dress.brought(T.tokens.slice(from, to), null, null) : broughtLike(from, to)));
      from = to;
    }
    return out;
  };
  /** Words of one line, each like the words beside it there where those are alike. */
  const broughtLike = (a: number, b: number): Atom[][] => {
    /** The nearest word to a side that both have. */
    const next = (from: number, step: 1 | -1): number => {
      for (let j = from; j >= 0 && j < T.tokens.length; j += step) if (kept.has(j)) return j;
      return -1;
    };
    /** Whether `now` left the look of a word as it was. */
    const same = (j: number): boolean => {
      const [x, z] = [B.tokens[older.get(j) ?? -1], N.tokens[kept.get(j) ?? -1]].map((t) => t?.atoms.find((q) => q.k === "char"));
      return x?.k !== "char" || z?.k !== "char" || x.run.rPr === z.run.rPr;
    };
    const [left, right] = [next(a - 1, -1), next(b, 1)];
    const [closer, other] = left >= 0 && (right < 0 || a - left <= right - b + 1) ? [left, right] : [right, left];
    // Words put in at the edge of a stretch that `now` made bold are outside it.
    const near = other >= 0 && !same(closer) && same(other) ? other : closer;
    // Told from the look the words beside them had, so that what `theirs` changed on both is on the new ones too.
    const [beside, like] = near < 0 ? [firstRun(base ?? theirs, base === null ? T.tokens : B.tokens), firstRun(now, N.tokens)] : [firstRun(base ?? theirs, B.tokens.slice(older.get(near))), firstRun(now, N.tokens.slice(kept.get(near)))];
    return dress.brought(T.tokens.slice(a, b), beside === null ? null : { run: beside, look: (base ?? theirs).look(runEl(beside)) }, like);
  };

  // Words that came under another style, their line joined onto another or given it, say themselves there what they kept.
  const joins = (i: number, j: number): boolean => {
    const [b, t] = [lineB[i] ?? 0, lineT[j] ?? 0];
    return base !== null && (parasT.length < parasB.length || isWhole(t) || styleIn(parasB[b]?.pPr ?? "") !== styleIn(parasT[t]?.pPr ?? ""));
  };
  const out: Atom[] = [];
  /** What of it is not as `now` had it. */
  const news = new Set<Atom>();
  /** Where in `out` each token of `theirs` stands. */
  const stand: { readonly j: number; readonly from: number; readonly to: number }[] = [];
  /** And each of `now`. */
  const standN: { readonly k: number; readonly from: number; readonly to: number }[] = [];
  const lay = (k: number): void => {
    for (const [a, b] of plan.put.get(k) ?? [])
      for (const [d, atoms] of brought(a, b).entries()) {
        stand.push({ j: a + d, from: out.length, to: out.length + atoms.length });
        out.push(...atoms);
        for (const a of atoms) news.add(a);
      }
  };
  const shifted = base === null ? new Map<string, number>() : shiftedMarks([base, B], [theirs, T], [now, N], toTheirs, toNow, (name) => only === null || ask.shifted.has(name.slice(name.indexOf(" ") + 1)));
  /** The changes of `theirs` over words some of which `now` took out or wrote anew: they would hold the rest alone. */
  const broken = new Set<string>();
  toTheirs.at.forEach((j, i) => {
    const [b, t] = [B.tokens[i]?.atoms[0], T.tokens[j]?.atoms[0]];
    if (b === undefined || t === undefined || (toNow.at[i] ?? -1) >= 0 || revsKey(b) === revsKey(t) || (B.tokens[i]?.reads ?? B.tokens[i]?.key)?.trim() === "") return;
    for (const w of revsOf(t)) broken.add(w.key);
  });
  for (const [k, j] of objects) plan.put.set(k, (plan.put.get(k) ?? []).filter(([a, b]) => a !== j || b !== j + 1));
  const waits = new Map<string, Atom>();
  /** Where in `out` each token of `now` stands that is struck there. */
  const struck: { readonly k: number; readonly from: number; readonly to: number }[] = [];
  const inNow = marksIn(now, N);
  /** The struck words that a mark of `now` is round: it stays round them too, so that a rejection leaves it on them. */
  const around = (name: string): { readonly least: number; readonly most: number } | null => {
    const [kind = "", ...rest] = name.split(" ");
    const [begin, end] = (kind.startsWith("<") ? ["<w:bookmarkStart", "<w:bookmarkEnd"] : ["start", "end"]).map((x) => inNow.get(`${x} ${rest.join(" ")}`));
    const own = begin === undefined || end === undefined ? [] : struck.filter((x) => begin <= x.k && x.k < end);
    return own.length === 0 ? null : { least: Math.min(...own.map((x) => x.from)), most: Math.max(...own.map((x) => x.to)) };
  };
  /** The marks of `now` less those that `theirs` set elsewhere, which wait for their place. */
  const staying = (marks: readonly Atom[]): Atom[] =>
    marks.filter((a) => {
      const name = a.k === "mark" ? now.mark(a) : null;
      if (a.k === "mark" && a.kind === "bookmark" && ask.goes?.has(name?.slice(name.indexOf(" ") + 1) ?? "") === true) {
        changed = true;
        return false;
      }
      if (name === null || !shifted.has(name)) return true;
      waits.set(name, a);
      return false;
    });
  const theirsOf = new Map([...kept].map(([j, k]) => [k, j] as const));
  /** A field of `now` once it holds what that of `theirs` does. */
  const given = (own: Token, to: Token, from: { readonly v: Version; readonly token: Token } | null, both: boolean): readonly Atom[] => {
    if (stamp !== null && own.field?.untracked != null) untracked.add(own.field.untracked);
    const made = dress.filled(own, to, from, both);
    if (made.wrap !== null) reopened.set(made.wrap.key, made.wrap);
    for (const a of made.atoms) news.add(a);
    return made.atoms;
  };
  const settle = (token: Token, k: number): void => {
    const i = inBase.get(k) ?? -1;
    const [object, to] = [token.atoms[0], T.tokens[objects.get(k) ?? -1]?.atoms[0]];
    if (object?.k === "item" && to?.k === "item") return untracked.add("the words of a text box or an equation"), void out.push({ ...object, xml: carry.piece(to.xml, theirs.n, theirs.part, now.part) });
    if (plan.gone.has(k)) {
      const pending = B.tokens[i]?.atoms.some((a) => revsOf(a).length > 0) === true;
      const own = token.atoms.some((a) => revsOf(a).some((w) => w.rev?.kind === "ins" && w.rev.author === stamp?.author));
      if (stamp !== null && token.key === ENDS) {
        const [end] = token.atoms;
        if (end?.k === "split") out.push({ ...end, p: { ...end.p, pPr: withMark(end.p.pPr, { kind: "del", author: stamp.author, date: stamp.date, id: "" }, () => carry.next()) } });
      } else if (stamp !== null && !pending && !own) {
        struck.push({ k, from: out.length, to: out.length + token.atoms.length });
        out.push(...token.atoms.map((a) => (revsOf(a).some((w) => w.rev?.kind === "del") ? a : { ...a, chain: [...a.chain, ...dress.mine("del")] })));
      }
      return;
    }
    const [b, t] = [B.tokens[i], T.tokens[i < 0 ? -1 : (toTheirs.at[i] ?? -1)]];
    // A field that both have and `base` has not, each with a value of its own.
    const twin = b !== undefined || token.field === undefined || token.field.box !== undefined || only !== null ? undefined : T.tokens.find((x, j) => x.key === token.key && !kept.has(j));
    if (twin !== undefined && twin.field?.value !== token.field?.value) {
      met.push(prefer);
      if (prefer === "now") return void out.push(...token.atoms);
      changed = true;
      return void out.push(...given(token, twin, null, true));
    }
    if (b === undefined || t === undefined) return void out.push(...token.atoms);
    const [text] = token.atoms;
    if (base !== null && text?.k === "item" && b.field?.box !== undefined && t.field?.box !== undefined && token.field?.box !== undefined && b.field.value !== t.field.value) {
      const xml = ask.box(b.field.box, t.field.box, token.field.box);
      if (xml !== text.xml) {
        changed = true;
        const made = { ...text, xml };
        news.add(made);
        token = { ...token, atoms: [made] };
      }
    }
    if (token.field !== undefined && b.field !== undefined && t.field !== undefined && fills(b, t) && t.field.value !== token.field.value) {
      const both = token.field.value !== b.field.value;
      if (both) met.push(prefer);
      if (both && prefer === "now") return void out.push(...token.atoms);
      changed = true;
      return void out.push(...given(token, t, base === null ? null : { v: base, token: b }, both));
    }
    // A field that counts and shows another number in `now` than it did is counted anew, whatever `theirs` tracked in it.
    const counted = [b, t].some(isMixed) && lettersOf(b) !== lettersOf(token);
    const states = counted ? ["", "", ""] : [stateOf(b), stateOf(t), stateOf(token)];
    const linked = base !== null && b.atoms[0] !== undefined && t.atoms[0] !== undefined && (boxKey(b.atoms[0]) !== boxKey(t.atoms[0]) || linkOf(lookAt(base, b.atoms[0]), base, b.atoms[0]) !== linkOf(lookAt(theirs, t.atoms[0]), theirs, t.atoms[0]));
    // Two that strike one word mean the same: it waits under the name it has.
    const alike = states[0] === "" && strikesIn(t) && strikesIn(token);
    const both = !alike && states[0] !== states[1] && states[1] !== states[2] && states[0] !== states[2];
    const link = (v: Version, a: Atom | undefined): string => (a === undefined ? "" : linkOf(lookAt(v, a), v, a));
    const bothLink = linked && base !== null && link(now, token.atoms[0]) !== link(base, b.atoms[0]) && link(now, token.atoms[0]) !== link(theirs, t.atoms[0]);
    if (both || bothLink) clash = true;
    const partly = revsOf(t.atoms[0] as Atom).some((w) => broken.has(w.key));
    if (partly && states[0] !== states[1]) clash = true;
    const decided = !alike && !partly && !plan.held.has(k) && !(both && ask.prefer === "now") && states[0] !== states[1] && states[1] !== states[2] && (only === null || [b, t].some((x) => x.atoms.some((a) => revsOf(a).some((w) => only.has(w.rev?.id ?? "")))));
    // A field that was struck is written in other marks than one that stands, and one that counts can show its old number
    // struck beside the new one: it comes as it is there.
    if (decided && (b.atoms.length !== t.atoms.length || [b, t].some(isMixed))) {
      changed = true;
      out.push(...dress.brought([t], null, null, true).flat());
      return;
    }
    // A mark that nobody wrote, as of Word's spell checker, can part what a field shows in one file alone. The field is one all the same.
    const isInPieces = new Set([b, t, token].map((some) => some.atoms.length)).size > 1;
    token.atoms.forEach((a, c) => {
      const [x, y] = isInPieces ? [undefined, undefined] : [b.atoms[c], t.atoms[c]];
      const its = isInPieces ? t.atoms[0] : y;
      let made: Atom = a;
      if (its !== undefined && decided && revsOf(b.atoms[0] as Atom).length > revsOf(t.atoms[0] as Atom).length) untracked.add(DECIDED);
      if (its !== undefined && decided) made = { ...made, chain: [...boxesOf(made), ...revsOf(its).map((w) => revsOf(a).find((own) => markKey(own.rev) === markKey(w.rev)) ?? dress.revision(w.key, w.name, w.rev as Rev))] };
      if (its !== undefined && linked && only === null && !(bothLink && ask.prefer === "now")) untracked.add("a link or a control");
      if (its !== undefined && linked && only === null && !(bothLink && ask.prefer === "now")) made = { ...made, chain: [...dress.chained({ ...its, chain: boxesOf(its) } as Atom), ...revsOf(made)] };
      if (base !== null && x !== undefined && y !== undefined && made.k !== "split" && made.run !== null && x.k !== "split" && y.k !== "split" && x.run !== null && y.run !== null && (only === null || decidedIn(x.run.rPr, y.run.rPr, only).size > 0)) {
        if (decidedIn(x.run.rPr, "").size > decidedIn(y.run.rPr, "").size) untracked.add(DECIDED);
        dress.style = styleIn(lookOf(lineT[toTheirs.at[i] ?? -1] ?? 0).pPr);
        const run = joins(i, toTheirs.at[i] ?? -1) && x.run.rPr !== y.run.rPr ? dress.runJoined(made.run, x.run.rPr, y.run.rPr, ask.prefer) : dress.runAs(made.run, { rPr: x.run.rPr, look: lookAt(base, x) }, { rPr: y.run.rPr, look: lookAt(theirs, y) }, ask.prefer);
        if (run !== made.run) made = { ...made, run } as Atom;
      }
      if (x?.k === "item" && y?.k === "item" && made.k === "item" && only === null) {
        const [p, q, r] = [x, y, made].map((o) => now.shape(o.xml, ask.anew)) as [string, string, string];
        if (p !== q && q !== r && !(ask.anew && [p, q].includes(""))) {
          if (p !== r) clash = true;
          if (p === r || ask.prefer === "theirs") untracked.add("a picture's size");
          if (p === r || ask.prefer === "theirs") made = { ...made, xml: framed(carry.piece(y.xml, theirs.n, theirs.part, now.part), token.field?.box === undefined ? "" : made.xml) };
        }
      }
      if (made !== a) changed = news.add(made).size > 0;
      out.push(made);
    });
  };
  /** The marks before a word of `now`: a place where a word can be parted goes with the word it is in. */
  const before = (marks: readonly Atom[], k: number): Atom[] => {
    const goes = plan.gone.has(k) || (k === N.tokens.length && plan.gone.has(k - 1));
    return staying(marks).flatMap((a) => (!goes || !isSoft(a) ? [a] : stamp === null ? [] : [{ ...a, chain: [...a.chain, ...dress.mine("del")] }]));
  };
  N.tokens.forEach((token, k) => {
    out.push(...before(token.marks, k));
    lay(k);
    const from = out.length;
    settle(token, k);
    standN.push({ k, from, to: out.length });
    const j = plan.gone.has(k) ? undefined : theirsOf.get(k);
    if (j !== undefined) stand.push({ j, from, to: out.length });
  });
  lay(N.tokens.length);
  /** The lines of the file, by the ends that stand in `out`: which lines of the two sides something in each is of, and the paragraph of `now` whose end it has. */
  const rows = [...out.flatMap((a, i) => (a.k === "split" ? [i] : [])), out.length].map((end, r, ends) => {
    const [from, isLast] = [r === 0 ? 0 : (ends[r - 1] ?? 0) + 1, r === ends.length - 1];
    const within = (x: { readonly from: number; readonly to: number }): boolean => x.to > x.from && x.from >= from && x.from <= end;
    const its = new Set([...stand.filter(within).map((x) => lineT[x.j] ?? 0), ...(isLast ? [parasT.length - 1] : [])]);
    const own = new Set([...standN.filter(within).map((x) => lineN[x.k] ?? 0), ...(isLast ? [parasN.length - 1] : [])]);
    const at = isLast ? parasN.length - 1 : (lineN[standN.find((x) => x.from === end && x.to > end)?.k ?? -1] ?? -1);
    return { its: [...its].sort((p, q) => p - q), own: [...own].sort((p, q) => p - q), end: parasN[at] ?? null };
  });
  if (met.length > 0) clash = true;
  const stands = met.length > 0 && met.every((x) => x === met[0]) ? (met[0] ?? null) : null;
  out.push(...before(N.tail, N.tokens.length));
  const lost = base === null || only !== null ? new Map<string, string>() : lostBookmarks(base, T, carry, (name) => (inNow.has(`<w:bookmarkStart ${name}`) ? null : (ask.comes?.get(name) ?? null)));
  const marks = marksOf(T).flatMap(({ atom, before }): Placed[] => {
    const name = theirs.mark(atom) ?? "";
    const own = waits.get(name);
    if (own !== undefined) return [{ atom: own, before, ...around(name) }];
    const id = atom.kind === "bookmark" ? lost.get(atom.id ?? "") : undefined;
    if (id !== undefined) return [{ atom: { ...atom, id, xml: atom.xml.replace(/(\sw:id=)"[^"]*"/u, `$1"${id}"`), chain: [] }, before }];
    return dress.remarks([atom]).map((made) => ({ atom: made, before }));
  });
  // A line on its way elsewhere is known at both its places by their marks.
  const moves = only !== null ? [] : marksOf(T).filter(({ atom }) => atom.kind === "move" && isNewMove(theirs, base, now, atom)).map(({ atom, before }) => ({ atom: { ...atom, xml: carry.piece(atom.xml, theirs.n, theirs.part, now.part), chain: [] }, before }));
  marks.push(...moves);
  if (marks.length > 0) changed = true;
  place(out, stand, marks);

  /** Whether the line of `now` that one of `theirs` is stands in a line of the file. */
  const isIn = (t: number, own: readonly number[]): boolean => (wasT[t] ?? -1) >= 0 && own.includes(wasN.indexOf(wasT[t] ?? -1));
  // An end can be put in and struck by two changes at once.
  const [endB, endT, endN] = [base === null ? parasT : parasB, parasT, parasN].map((some) => pendingEnd(some.at(-1)?.pPr ?? "")) as [Prop[], Prop[], Prop[]];
  const by = (some: readonly Prop[]): string => some.map((p) => [p.name, ...["author", "date"].map((k) => new RegExp(`\\sw:${k}="([^"]*)"`, "u").exec(p.xml)?.[1] ?? "")].join("\u0001")).join("\u0002");
  const asked = (some: readonly Prop[]): boolean => some.some((p) => only?.has(/\sw:id="([^"]*)"/u.exec(p.xml)?.[1] ?? "") === true);
  const marked = ask.endStays !== true && by(endB) !== by(endT) && by(endT) !== by(endN) && (only === null || asked(endB) || asked(endT));
  // A line that both strike waits under the name it has; one that waits as new in `now` can be struck.
  const goes = (some: readonly Prop[]): boolean => some.some((p) => p.name === "w:del" || p.name === "w:moveFrom");
  const putIn = endB.length === 0 && goes(endT) && !goes(endN) ? endN : [];
  const splits = out.filter((a) => a.k === "split");
  /** The line of `theirs` that a line of the file is, and its properties: a line that `now` alone has keeps its own. */
  const laid = rows.map(({ its, own, end }, r) => {
    const t = its.find((k) => isIn(k, own)) ?? its.find((k) => (wasT[k] ?? -1) >= 0) ?? its[0];
    const isLast = r === rows.length - 1;
    const isNew = (k: number): boolean => (wasN[k] ?? -1) < 0;
    let look: LineLook = { pPr: plainOf(end?.pPr ?? ""), isDecided: false };
    if (t !== undefined && (isIn(t, own) || own.length === 0 || !own.every(isNew))) look = lookOf(t);
    else if (t !== undefined) {
      // A line of `now`'s making in one that `theirs` made too, or changed as a whole.
      const from = B.tokens.findIndex((_, i) => (toTheirs.at[i] ?? -1) >= 0 && lineT[toTheirs.at[i] ?? -1] === t);
      const b = parasB[(wasT[t] ?? -1) >= 0 ? (wasT[t] ?? 0) : (lineB[from] ?? 0)];
      const n = parasN[own.at(-1) ?? 0];
      if (b !== undefined && n !== undefined) look = merged(b, parasT[t] as Para, n, T.tokens.filter((_, k) => lineT[k] === t));
    }
    let { pPr } = look;
    const was = plainOf(end?.pPr ?? "");
    if (isGroup) {
      if (end === null) pPr = wrapped("pPr", propsIn(pPr).filter((q) => q.name !== "w:pPrChange" || (t !== undefined && isWhole(t))), pPr);
      pPr = markedWith(pPr, pendingEnd(splits[r]?.p.pPr ?? end?.pPr ?? ""));
    }
    if (stamp !== null && end !== null && !look.isDecided && pPr !== was) pPr = recordedPara(was, pPr, stamp, () => carry.next());
    if (isLast && marked && !(endB.length === 0 && goes(endT) && goes(endN))) pPr = markedWith(pPr, [...putIn, ...endT.map((p) => ({ ...p, xml: dress.mapped(p) }))]);
    if (pPr !== was) changed = true;
    return { t, pPr };
  });
  if (dress.clash) clash = true;
  if (!changed) return { xml: null, clash, stands, untracked: [] };
  // What reads as nothing leaves a change with the words that stood in it.
  const holding = (some: readonly Atom[]): Set<string> => new Set(some.flatMap((a) => (a.k === "mark" || (a.k === "item" && a.key === "") ? [] : revsOf(a).map((w) => w.key))));
  const [held, holds] = [holding(N.tokens.flatMap((t) => t.atoms)), holding(out)];
  out.forEach((a, i) => {
    if (a.k !== "split" && revsOf(a).some((w) => held.has(w.key) && !holds.has(w.key))) out[i] = { ...a, chain: a.chain.filter((w) => w.rev === null || !held.has(w.key) || holds.has(w.key)) };
  });
  // A comment's own mark stands in a change as words do.
  const [marksB, marksT] = [base === null ? null : { v: base, row: B }, { v: theirs, row: T }].map((x) => new Map(x === null ? [] : marksOf(x.row).flatMap(({ atom }) => [[x.v.mark(atom), atom] as const])));
  out.forEach((a, i) => {
    const name = a.k === "mark" ? now.mark(a) : null;
    const [b, t] = [marksB?.get(name), marksT?.get(name)];
    if (a.k !== "mark" || name === null || b === undefined || t === undefined || revsKey(b) !== revsKey(a) || revsKey(t) === revsKey(b) || (only !== null && !revsOf(b).some((w) => only.has(w.rev?.id ?? "")))) return;
    out[i] = { ...a, chain: [...boxesOf(a), ...revsOf(t).map((w) => dress.revision(w.key, w.name, w.rev as Rev))] };
  });
  // What came goes into the run beside it where they look alike, but for the number of a tracked change of look.
  const like = (r: Run): string => r.rPr.replace(/(<w:rPrChange\b[^>]*?\sw:id=)"[^"]*"/gu, "$1");
  for (let i = 1; i < out.length; i++) {
    const [a, b] = [out[i - 1] as Atom, out[i] as Atom];
    if (a.k !== "char" || b.k !== "char" || a.run.key === b.run.key || !(news.has(a) || news.has(b)) || like(a.run) !== like(b.run)) continue;
    if (news.has(b)) news.add((out[i] = { ...b, run: a.run }));
    else for (let k = i - 1; k >= 0 && news.has(out[k] as Atom) && (out[k] as { run?: Run }).run?.key === a.run.key; k--) out[k] = { ...(out[k] as typeof a), run: b.run };
  }
  // A mark between words of one change, or of one control, is in it with them: outside, it would cut that in two.
  for (let i = 1; i < out.length - 1; i++) {
    const a = out[i] as Atom;
    const isNothing = (x: Atom): boolean => x.k === "mark" || (x.k === "item" && x.key === "");
    if (!isNothing(a) || a.chain.length > 0) continue;
    const next = out.slice(i + 1).find((x) => !isNothing(x))?.chain ?? [];
    const before = out[i - 1]?.chain ?? [];
    const apart = before.findIndex((w, d) => w.key !== next[d]?.key);
    const both = apart < 0 ? before : before.slice(0, apart);
    if (both.length > 0 && (before.length === next.length || both.some((w) => w.name === "w:sdt"))) out[i] = { ...a, chain: both.length === before.length ? before : both.slice(0, both.findLastIndex((w) => w.name === "w:sdt") + 1) };
  }
  if (reopened.size > 0) out.forEach((a, i) => (out[i] = { ...a, chain: a.chain.map((w) => reopened.get(w.key) ?? w) }));
  // One that stands round the paragraph in `now` stays there.
  if (now.round !== undefined) out.forEach((a, i) => (out[i] = { ...a, chain: a.chain.filter((w) => w.key !== now.round?.key) }));
  const round = reopened.get(now.round?.key ?? "")?.open;
  const writer = new Writer({ next: () => carry.next() });
  const had = new Set<string>();
  if (!isGroup) return { xml: apart(writer.paragraphs(out, { ...(parasN[0] as Para), pPr: laid[0]?.pPr ?? "" }), had, () => carry.next()), ...(round === undefined ? {} : { round }), clash, stands, untracked: [...untracked] };
  // Each line of `theirs` has the name it has there, and one that `now` has keeps it, where that program keeps names at all.
  const known = new Map(parasN.flatMap((p) => (idOf(p.open) === "" ? [] : [[idOf(p.open), p.open] as const])));
  const isNamed = parasT.some((p) => known.has(idOf(p.open)));
  const taken = new Set<string>();
  const opens = rows.map(({ own, end }, r) => {
    const { t } = laid[r] ?? {};
    const its = isNamed && t !== undefined && (isIn(t, own) || (wasT[t] ?? -1) < 0) ? (parasT[t]?.open ?? "") : "";
    // Of a group, what holds the last words has the name of the last paragraph, or of the first where that is left alone.
    const mine = rows.length === 1 ? (parasN[0]?.open ?? "") : (end?.open ?? "<w:p>");
    const free = (x: string): boolean => idOf(x) === "" || !taken.has(idOf(x));
    const kept = known.get(idOf(its));
    const open = idOf(its) !== "" ? (kept !== undefined && free(kept) ? kept : carry.opening(its)) : free(mine) ? mine : "<w:p>";
    taken.add(idOf(open));
    return open;
  });
  let from = 0;
  const lines = rows.map(({ its, own }, r): MergedLine => {
    const split = out.findIndex((a, i) => i >= from && a.k === "split");
    const to = split < 0 ? out.length : split;
    const xml = apart(writer.paragraphs(out.slice(from, to), { at: -1, mark: null, open: opens[r] ?? "<w:p>", pPr: laid[r]?.pPr ?? "" }), had, () => carry.next());
    from = to + 1;
    return { xml, theirs: its.map((k) => parasT[k]?.at ?? -1), now: own.map((k) => parasN[k]?.at ?? -1) };
  });
  return { xml: lines.map((l) => l.xml).join(""), lines, clash, stands, untracked: [...untracked] };
}

/** The atoms of a paragraph with the marks of moves that stand beside it, which are as good in it. */
const withLoose = (v: Version, atoms: readonly Atom[], first: boolean, last: boolean): Atom[] => {
  const inside = (some: readonly number[]): Atom[] => some.map((el) => ({ ...rangeMark(v.n, el, "after"), outside: undefined }) as unknown as Atom);
  return [...(first ? inside(v.loose.before) : []), ...atoms, ...(last ? inside(v.loose.after) : [])];
};
const isNewMove = (theirs: Version, base: Version | null, now: Version, a: Extract<Atom, { k: "mark" }>): boolean => {
  const name = theirs.mark(a)?.replace(/^\S+ /u, "");
  return name !== undefined && base?.hasMove(name) !== true && !now.hasMove(name);
};
/** The marks of a row, each with the token it stands before; the row's length for one at its end. */
const marksOf = ({ tokens, tail }: Row): { readonly atom: Extract<Atom, { k: "mark" }>; readonly before: number }[] =>
  [...tokens.map((t) => t.marks), tail].flatMap((marks, before) => marks.flatMap((atom) => (atom.k === "mark" ? [{ atom, before }] : [])));
const marksIn = (v: Version, row: Row): Map<string, number> =>
  new Map(
    marksOf(row).flatMap(({ atom, before }) => {
      const name = v.mark(atom);
      return name === null ? [] : [[name, before] as const];
    }),
  );
type Side3 = readonly [Version, Row];
/**
 * The ends of comments and bookmarks round which `theirs` changed the words, or which it set elsewhere, and `now` did
 * neither: by name, the token of `theirs` that each stands before there.
 */
function shiftedMarks([b, B]: Side3, [t, T]: Side3, [n, N]: Side3, toTheirs: Diff, toNow: Diff, asked: (name: string) => boolean): Map<string, number> {
  const [inB, inT, inN] = [marksIn(b, B), marksIn(t, T), marksIn(n, N)];
  /** Whether a mark has the same words to both sides as it had. */
  const stays = (d: Diff, p: number, q: number, length: number): boolean =>
    (p === 0 ? q === 0 : d.at[p - 1] === q - 1) && (p === B.tokens.length ? q === length : d.at[p] === q);
  const out = new Map<string, number>();
  for (const [name, p] of inB) {
    const [q, r] = [inT.get(name), inN.get(name)];
    if (q === undefined || r === undefined || !asked(name) || stays(toTheirs, p, q, T.tokens.length)) continue;
    if (stays(toNow, p, r, N.tokens.length)) out.set(name, q);
  }
  return out;
}
/**
 * The bookmarks round words of `theirs` that neither other file has, by their ids there with new ones: whoever changed the
 * words let them go. And those that `now` has in another line and that come with their words, `comes`, with the ids they have there.
 */
function lostBookmarks(base: Version, T: Row, carry: Carrying, comes: (name: string) => string | null): Map<string, string> {
  const all = marksOf(T).map(({ atom }) => atom);
  const out = new Map<string, string>();
  for (const { id, xml } of all) {
    const name = xml.startsWith("<w:bookmarkStart") ? /\sw:name="([^"]*)"/u.exec(xml)?.[1] : undefined;
    if (id === null || name === undefined || name === "_GoBack" || !all.some((x) => x.id === id && x.xml.startsWith("<w:bookmarkEnd"))) continue;
    const own = comes(name);
    if (own !== null) out.set(id, own);
    else if (!base.n.t.source.includes(` w:name="${name}"`) && carry.takesBookmark(name)) out.set(id, String(carry.next()));
  }
  return out;
}
/** A mark with the token of `theirs` that it stands before there; it begins no later in `out` than at `least`, and ends no sooner than at `most`. */
interface Placed {
  readonly atom: Atom;
  readonly before: number;
  readonly least?: number;
  readonly most?: number;
}
/**
 * Puts marks into `out`, given as they follow each other in `theirs`: what begins there goes before the next word of
 * `theirs` that stands, what ends after the last, and never before what began it.
 */
function place(out: Atom[], stand: readonly { readonly j: number; readonly from: number; readonly to: number }[], marks: readonly Placed[]): void {
  const opens = (a: Atom): boolean => a.k === "mark" && (a.kind === "start" || a.xml.startsWith("<w:bookmarkStart"));
  const nameOf = (a: Atom): string | null => (a.k === "mark" ? `${["start", "end", "ref"].includes(a.kind) ? "comment" : a.kind} ${a.id ?? ""}` : null);
  const began = new Map<string | null, number>();
  // What stays where it is holds its other half to its side: before the first of the ends that stand together, or behind the start.
  const stays = new Map<string | null, number>();
  out.forEach((a, i) => {
    if (a.k !== "mark" || a.kind === "ref") return;
    if (opens(a)) return void began.set(nameOf(a), i + 1);
    let from = i;
    while (from > 0 && out[from - 1]?.k === "mark" && !opens(out[from - 1] as Atom)) from--;
    stays.set(nameOf(a), from);
  });
  const at = marks.map(({ atom, before, least: first = out.length, most: end = 0 }, order) => {
    const id = nameOf(atom);
    const next = Math.min(stays.get(id) ?? out.length, stand.filter((x) => x.j >= before).reduce((least, x) => Math.min(least, x.from), first));
    const last = stand.filter((x) => x.j < before).reduce((most, x) => Math.max(most, x.to), end);
    if (opens(atom)) began.set(id, next);
    return { atom, order, at: opens(atom) ? next : Math.max(last, began.get(id) ?? 0) };
  });
  for (const { atom, at: to } of at.sort((x, y) => y.at - x.at || y.order - x.order)) out.splice(to, 0, atom);
}

const BOX_TEXT = /<w:txbxContent\b(?:(?!<w:txbxContent\b).)*?<\/w:txbxContent>/gsu;
/** A text box in the frame that `theirs` gave it, `frame`, with the paragraphs of another, `words`; "" for its own. */
function framed(frame: string, words: string): string {
  const all = words.match(BOX_TEXT) ?? [];
  let k = 0;
  return all.length === 0 ? frame : frame.replace(BOX_TEXT, (own) => all[Math.min(k++, all.length - 1)] ?? own);
}
const lettersOf = ({ atoms }: Token): string => atoms.map((a) => (a.k === "char" ? a.ch : "")).join("");

const lookAt = (v: Version, a: Atom): Look => (a.k === "split" || a.run === null ? NO_LOOK : v.look(runEl(a.run)));
/** The first run whose words show a look, which a field's code has not. */
const firstRun = (v: Version, tokens: readonly { readonly atoms: readonly Atom[] }[]): Run | null => {
  for (const t of tokens) for (const a of t.atoms) if ((a.k === "char" || a.k === "item") && a.run !== null && v.look(runEl(a.run)).size > 0) return a.run;
  return null;
};

/** What `theirs` has on its way into `now`: its runs as `now` writes runs, its links and revisions. */
class Dress {
  clash = false;
  /** The style of the paragraph the words go into. */
  style: string | null = null;
  readonly boxes = new Map<string, Wrap>();
  readonly #fresh = new Map<string, Wrap>();
  readonly #runs = new Map<string, Run>();
  readonly #theirs: Version;
  readonly #now: Version;
  readonly #carry: Carrying;
  readonly #ask: Pick<Asking, "stamp" | "habit">;

  constructor(theirs: Version, now: Version, carry: Carrying, ask: Pick<Asking, "stamp" | "habit">) {
    [this.#theirs, this.#now, this.#carry, this.#ask] = [theirs, now, carry, ask];
  }
  readonly mapped = (p: Prop): string => this.#carry.loose(p.xml, this.#theirs.part, this.#now.part);

  /** A revision of `theirs`, new in `now`; words between two of its own stand in one. */
  revision(key: string, name: string, rev: Rev): Wrap {
    const had = this.#fresh.get(key) ?? { name, open: "", close: `</${name}>`, key: `0|${key}`, rev };
    this.#fresh.set(key, had);
    return had;
  }
  chained(a: Atom): Wrap[] {
    return a.chain.map((w) => {
      if (w.rev !== null) return this.revision(w.key, w.name, w.rev);
      const had = this.boxes.get(w.key) ?? { ...w, open: this.#carry.loose(w.open, this.#theirs.part, this.#now.part), key: `t|${w.key}` };
      this.boxes.set(w.key, had);
      return had;
    });
  }
  mine(kind: "ins" | "del"): Wrap[] {
    const { stamp } = this.#ask;
    return stamp === null ? [] : [this.revision(`own ${kind}`, `w:${kind}`, { kind, author: stamp.author, date: stamp.date, id: "" })];
  }
  /** A run of `now` with what differs between two runs of the other versions. */
  runAs(n: Run, from: { rPr: string; look: Look }, to: { rPr: string; look: Look }, prefer: "now" | "theirs", stamp = this.#ask.stamp): Run {
    // A run with no words, as a field's begin, has no look to tell.
    if (from.look.size === 0 || to.look.size === 0) return n;
    const turns = turnsOf(from.look, to.look).filter((t) => t.name !== "link to" && !this.#ask.habit(t));
    const decided = decidedIn(from.rPr, to.rPr);
    if (turns.length + decided.size === 0) return n;
    const key = [n.key, from.rPr, to.rPr, prefer, stamp === null].join("\u0000");
    const had = this.#runs.get(key);
    if (had !== undefined) return had;
    const p = patched("rPr", { base: from.rPr, theirs: to.rPr, now: n.rPr }, new Set([...elementsOf("rPr", turns), ...decided]), prefer, this.mapped);
    if (p.clash) this.clash = true;
    const rStyle = /<w:rStyle\s+w:val="([^"]*)"/u.exec(p.xml)?.[1] ?? null;
    const xml = p.clash ? p.xml : outright("rPr", p.xml, turns, this.#now.plain(this.style, rStyle));
    const made = xml === n.rPr ? n : { ...n, key: `${n.key}/${String(this.#runs.size)}`, rPr: stamp === null || decided.size > 0 ? xml : recorded(n.rPr, xml, stamp, () => this.#carry.next()) };
    this.#runs.set(key, made);
    return made;
  }
  /** A run that came under another style: what `theirs` has it say itself, whether or not it looks otherwise for that. */
  runJoined(n: Run, from: string, to: string, prefer: "now" | "theirs"): Run {
    const all = [...propsIn(from), ...propsIn(to)].map((p) => p.name).filter((name) => name !== "w:rPrChange");
    const p = patched("rPr", { base: from, theirs: to, now: n.rPr }, new Set(all), prefer, this.mapped);
    const { stamp } = this.#ask;
    return p.changed ? { ...n, key: `${n.key}/joined ${to}`, rPr: stamp === null ? p.xml : recorded(n.rPr, p.xml, stamp, () => this.#carry.next()) } : n;
  }
  /**
   * What a form's field of `now` holds once it holds what that of `theirs` does, in the look its words have in `now`.
   * `both`: `now` gave it another value too, which is struck where changes are tracked.
   */
  filled(own: Token, to: Token, from: { readonly v: Version; readonly token: Token } | null, both: boolean): { readonly atoms: Atom[]; readonly wrap: Wrap | null } {
    const [first] = own.atoms;
    const [filled, wrap] = [to.field, own.field?.wrap ?? null];
    const [mine, its] = [own.field?.words, filled?.words];
    if (mine !== undefined && its !== undefined) {
      const held = this.#held({ ...own, atoms: own.atoms.slice(...mine) }, { ...to, atoms: to.atoms.slice(...its) }, from === null ? null : { ...from, token: { ...from.token, atoms: from.token.atoms.slice(...(from.token.field?.words ?? [0, 0])) } }, both, first?.chain ?? [], to.atoms[0]?.chain.length ?? 0);
      return { atoms: [...own.atoms.slice(0, mine[0]), ...held, ...own.atoms.slice(mine[1])], wrap };
    }
    if (wrap === null) {
      const data = to.atoms[0];
      if (first?.k !== "item" || data?.k !== "item") return { atoms: [...own.atoms], wrap };
      return { atoms: [{ ...first, xml: olderAs(first.xml, data.xml) }, ...own.atoms.slice(1)], wrap };
    }
    const at = first?.chain.findIndex((w) => w.key === wrap.key) ?? -1;
    const round = [...(at < 0 ? (first?.chain ?? []) : (first?.chain.slice(0, at) ?? [])), wrap];
    const some = this.#held(at < 0 ? { ...own, atoms: [] } : own, to, from, both, round, (to.atoms[0]?.chain.findIndex((w) => w.key === filled?.wrap?.key) ?? -1) + 1);
    const isLeft = some.some((a) => a.k !== "mark" && !a.chain.some((w) => w.rev?.kind === "del" || w.rev?.kind === "moveFrom"));
    // Where nothing is left in it, a run with no words keeps it in the file, and the look of the next ones.
    const kept: Atom[] = isLeft ? [] : [{ k: "item", key: "", xml: "", at: -1, run: { key: "none", open: "<w:r>", rPr: firstRun(this.#now, [own])?.rPr ?? "" }, chain: round }];
    return { atoms: [...some, ...kept], wrap: { ...wrap, open: openedAs(wrap.open, filled?.wrap?.open ?? "") } };
  }
  /** The words that a field of `now` holds then, each in the wrappers `round`; `depth`: so many stand round those of `theirs`. */
  #held(own: Token, to: Token, from: { readonly v: Version; readonly token: Token } | null, both: boolean, round: readonly Wrap[], depth: number): Atom[] {
    const [run, like] = [from === null ? null : firstRun(from.v, [from.token]), firstRun(this.#now, [own])];
    const theirs = this.brought([to], run === null || from === null ? null : { run, look: from.v.look(runEl(run)) }, like, true).flat();
    const news = theirs.filter((a) => !(a.k === "item" && a.key === "⟦w:sdt⟧")).map((a) => ({ ...a, chain: [...round, ...a.chain.slice(depth)] }) as Atom);
    const revsIn = (a: Atom): readonly Wrap[] => a.chain.slice(round.length).filter((w) => w.rev !== null);
    const revised = (some: readonly Atom[]): boolean => some.some((a) => revsIn(a).length > 0);
    // What is tracked in `theirs`, or decided there, comes as it is.
    if (this.#ask.stamp === null || own.field?.untracked != null || (!both && (revised(news) || revised(own.atoms)))) return [...news, ...own.atoms.filter((a) => a.k === "mark")];
    const [struck, put] = [this.mine("del"), this.mine("ins")];
    const old = own.atoms.flatMap((a): Atom[] => {
      if (a.k === "mark") return [a];
      const revs = revsIn(a).map((w) => w.rev);
      if (revs.some((r) => r?.kind === "ins" && r.author === this.#ask.stamp?.author)) return [];
      return [revs.some((r) => r?.kind === "del") ? a : { ...a, chain: [...a.chain, ...struck] }];
    });
    const fresh = news.flatMap((a): Atom[] => {
      const revs = revsIn(a);
      if (revs.some((w) => w.rev?.kind === "del" || w.rev?.kind === "moveFrom")) return [];
      return [revs.length > 0 ? a : ({ ...a, chain: [...a.chain, ...put] } as Atom)];
    });
    return [...old, ...fresh];
  }
  /** The marks among some of a comment that is brought. */
  remarks(marks: readonly Atom[]): Atom[] {
    return marks.flatMap((a): Atom[] => {
      const xml = a.k !== "mark" || !["start", "end", "ref"].includes(a.kind) ? null : this.#carry.mark(a.xml);
      if (xml === null || a.k !== "mark") return [];
      const run = a.run === null ? null : { ...a.run, key: `t|${a.run.key}`, open: "<w:r>", rPr: this.mapped({ name: "w:rPr", xml: a.run.rPr }) };
      return [{ ...a, xml, run, chain: [] }];
    });
  }
  /** Words of `theirs`: `beside` is a run whose look they are told from, and `like` what that run is in `now`; `decided`: they were there. */
  brought(tokens: readonly Token[], beside: { readonly run: Run; readonly look: Look } | null, like: Run | null, decided = false): Atom[][] {
    // A run without words, as one with the mark of a field, shows no look that could be told from another's.
    const runOf = (r: Run): Run =>
      beside === null || like === null || this.#theirs.look(runEl(r)).size === 0
        ? { ...r, key: `t|${r.key}`, open: "<w:r>", rPr: this.mapped({ name: "w:rPr", xml: r.rPr }) }
        : this.runAs(like, { rPr: beside.run.rPr, look: beside.look }, { rPr: r.rPr, look: this.#theirs.look(runEl(r)) }, "theirs", null);
    return tokens.map((t) =>
      t.atoms.flatMap((x): Atom[] => {
        if (x.k === "mark") return [];
        if (x.k === "split") {
          const own = paraOf(this.#now.n, this.#now.el);
          const plain = wrapped("pPr", propsIn(own.pPr).filter((p) => p.name !== "w:sectPr" && p.name !== "w:pPrChange"), own.pPr);
          const mark = this.#ask.stamp === null ? null : { kind: "ins" as const, author: this.#ask.stamp.author, date: this.#ask.stamp.date, id: "" };
          // An end that waits as a tracked change in `theirs` keeps whose it is.
          const pending = pendingEnd(x.p.pPr);
          // Where the end that waits is the one behind, this is the end that the line had.
          const { group } = this.#theirs;
          const isOld = group !== undefined && pendingEnd(paraOf(this.#theirs.n, group.at(-1) ?? 0).pPr).some((p) => p.name === "w:ins");
          const pPr = pending.length > 0 ? markedWith(plain, pending.map((p) => ({ ...p, xml: this.mapped(p) }))) : mark === null || isOld ? plain : withMark(plain, mark, () => this.#carry.next());
          return [{ ...x, chain: [], p: { ...own, open: "<w:p>", pPr } }];
        }
        const chain = [...this.chained(x), ...(revsOf(x).length === 0 && !decided ? this.mine("ins") : [])];
        if (x.k === "char") return [{ ...x, chain, run: runOf(x.run) }];
        return [{ ...x, chain, xml: this.#carry.piece(x.xml, this.#theirs.n, this.#theirs.part, this.#now.part), run: x.run === null ? null : runOf(x.run) }];
      }),
    );
  }
}

const styleIn = (pPr: string): string | null => /<w:pStyle\s+w:val="([^"]*)"/u.exec(pPr)?.[1] ?? null;

/**
 * A new paragraph of `theirs` in the look that `now` gives one it looks like there; tracked by its caller. `like`: that
 * one in `base`, so that what `theirs` changed on both is on the new one too.
 */
export function paragraphLike(made: Version, like: Version, likeThere: Version, now: Version, carry: Carrying, asked: Pick<Asking, "habit">): string | null {
  const row = (v: Version, side: string) => rowOf(atomsOf(v.n, v.el, side), (a) => v.object(a.xml, a.key));
  const [M, L, N] = [row(made, "t"), row(like, "l"), row(now, "n")];
  // The run beside it that `now` left as it was says how the line looks there; one word made bold does not.
  const kept = [...diffOf(L.tokens, N.tokens).at].flatMap((k, i) => {
    const [l, n] = [firstRun(like, L.tokens.slice(i, i + 1)), k < 0 ? null : firstRun(now, N.tokens.slice(k, k + 1))];
    return l !== null && n !== null && l.rPr === n.rPr ? [[l, n] as const] : [];
  })[0];
  const [beside, run] = kept ?? [firstRun(like, L.tokens), firstRun(now, N.tokens)];
  // What the program did to the line beside it is its doing here too; what the new line has beyond that is the line's own.
  const there = firstRun(likeThere, rowOf(atomsOf(likeThere.n, likeThere.el, "h"), (a) => likeThere.object(a.xml, a.key)).tokens);
  const did = new Set([...turnsOf(like.own, likeThere.own), ...(beside === null || there === null ? [] : turnsOf(like.look(runEl(beside)), likeThere.look(runEl(there))))].map(turnKey));
  const ask = { habit: (t: Turn): boolean => asked.habit(t) && did.has(turnKey(t)) };
  // One that ends a section comes as it is, with its pages and heads.
  if (paraOf(made.n, made.el).pPr.includes("<w:sectPr")) return null;
  if ((M.tokens.length > 0 && (beside === null || run === null)) || [...M.tokens.flatMap((t) => t.marks), ...M.tail].some((a) => a.k === "mark" && a.kind === "bookmark")) return null;
  const dress = new Dress(made, now, carry, { ...ask, stamp: null });
  dress.style = styleIn(paraOf(now.n, now.el).pPr);
  // Where both made the line beside it look otherwise, and this one looks as that did, it does so in `now` too.
  const [was, is, own] = [beside === null ? NO_LOOK : like.look(runEl(beside)), there === null ? NO_LOOK : likeThere.look(runEl(there)), firstRun(made, M.tokens)];
  const stayed = own !== null && turnsOf(was, is).some((t) => !asked.habit(t) && (made.look(runEl(own)).get(t.name) ?? null) === t.was);
  const atoms = dress.brought(M.tokens, beside === null ? null : { run: beside, look: was }, stayed ? beside : run).flatMap((some, k) => [...dress.remarks(M.tokens[k]?.marks ?? []), ...some]);
  const [pm, pn] = [paraOf(made.n, made.el), paraOf(now.n, now.el)];
  const turns = turnsOf(like.own, made.own).filter((t) => !ask.habit(t));
  const plain = wrapped("pPr", propsIn(pn.pPr).filter((p) => p.name !== "w:sectPr" && p.name !== "w:pPrChange"), pn.pPr);
  const p = patched("pPr", { base: paraOf(like.n, like.el).pPr, theirs: pm.pPr, now: plain }, elementsOf("pPr", turns), "theirs", dress.mapped);
  const pPr = withMark(outright("pPr", p.xml, turns, now.plain(styleIn(p.xml), null)), pm.mark, () => carry.next());
  const writer = new Writer({ next: () => carry.next() });
  return `${carry.opening(pm.open)}${pPr}${writer.content([...atoms, ...dress.remarks(M.tail)])}</w:p>`;
}

const idOf = (open: string): string => /\sw14:paraId="([^"]*)"/u.exec(open)?.[1] ?? "";
const turnKey = ({ name, was, now }: Turn): string => [name, was, now].join("\u0000");
const linkOf = (look: Look, _v: Version, a: Atom): string => look.get("link to") ?? boxesOf(a).map((w) => w.name).join("|");
const markKey = (r: Rev | null): string => (r === null ? "" : [r.kind, r.author, r.date].join("\u0001"));

/** A paragraph's properties with its mark inserted or deleted as `rev` says, or as neither. */
export function withMark(pPr: string, rev: Rev | null, next: () => number): string {
  return markedWith(pPr, rev === null ? [] : [{ name: `w:${rev.kind}`, xml: `<w:${rev.kind} w:id="${String(next())}" w:author="${escaped(rev.author)}" w:date="${escaped(rev.date)}"/>` }]);
}
const MARK = /^w:(?:ins|del|moveFrom|moveTo)$/u;
/** The pending changes of a paragraph's end, by its properties. */
export const pendingEnd = (pPr: string): Prop[] => propsIn(propsIn(pPr).find((p) => p.name === "w:rPr")?.xml ?? "").filter((p) => MARK.test(p.name));
export function markedWith(pPr: string, marks: readonly Prop[]): string {
  const rPr = propsIn(pPr).find((p) => p.name === "w:rPr");
  const props = [...marks, ...propsIn(rPr?.xml ?? "").filter((p) => !MARK.test(p.name))];
  if (props.length === 0) return wrapped("pPr", propsIn(pPr).filter((p) => p.name !== "w:rPr"), pPr);
  return withProp("pPr", pPr, { name: "w:rPr", xml: `<w:rPr>${props.map((p) => p.xml).join("")}</w:rPr>` });
}
export const escaped = (s: string): string => s.replace(/&/gu, "&amp;").replace(/</gu, "&lt;").replace(/"/gu, "&quot;");

/** A paragraph's markup with an id of its own for each run's tracked change of format; `had`: those that others have. */
function apart(xml: string, had: Set<string>, next: () => number): string {
  return xml.replace(/(<w:rPrChange\s+w:id=")([^"]*)"/gu, (whole, open: string, id: string) => {
    if (!had.has(id)) return (had.add(id), whole);
    return `${open}${String(next())}"`;
  });
}

/** New run properties with the old ones recorded as a tracked change of format; one pending already stays. */
function recorded(was: string, now: string, stamp: TurnStamp, next: () => number): string {
  if (now.includes("<w:rPrChange")) return now;
  const old = propsIn(was).filter((p) => !/^w:(?:ins|del|moveFrom|moveTo)$/u.test(p.name));
  const xml = `<w:rPrChange w:id="${String(next())}" w:author="${escaped(stamp.author)}" w:date="${escaped(stamp.date)}"><w:rPr>${old.map((p) => p.xml).join("")}</w:rPr></w:rPrChange>`;
  return `${now === "" ? "<w:rPr>" : now.replace(/<\/w:rPr>$/u, "")}${xml}</w:rPr>`;
}
export function recordedPara(was: string, now: string, stamp: TurnStamp, next: () => number): string {
  if (now.includes("<w:pPrChange")) return now;
  const [old, own] = [was, now].map((x) => propsIn(x).filter((p) => p.name !== "w:rPr" && p.name !== "w:sectPr")) as [Prop[], Prop[]];
  // What its end alone looks like is none of its properties.
  if (old.map((p) => p.xml).join("") === own.map((p) => p.xml).join("")) return now;
  const xml = `<w:pPrChange w:id="${String(next())}" w:author="${escaped(stamp.author)}" w:date="${escaped(stamp.date)}"><w:pPr>${old.map((p) => p.xml).join("")}</w:pPr></w:pPrChange>`;
  return `${now === "" ? "<w:pPr>" : now.replace(/<\/w:pPr>$/u, "")}${xml}</w:pPr>`;
}
export { lookKey };
