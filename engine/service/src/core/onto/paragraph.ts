// One paragraph in three versions made one: what `theirs` did to its words, to their looks, to the tracked changes and
// links they stand in, and to the paragraph's own look, put onto `now`'s, whose every other run stays as it is.
import type { TurnStamp } from "@agentic-office/types";
import type { PartName } from "@agentic-office/types";
import { atomsOf, paraOf, type Atom, type Rev, type Run, type Wrap } from "../bring/atoms.ts";
import { Writer } from "../bring/emit.ts";
import { keyOf as lookKey, turnsOf, type Look, type Turn } from "../compare/look.ts";
import type { Named } from "../wml/index.ts";
import type { Carrying } from "./carry.ts";
import { decidedIn, elementsOf, outright, patched, propsIn, withProp, wrapped, type Prop } from "./props.ts";
import { boxesOf, diffOf, ENDS, planOf, threeOf, revsKey, revsOf, rowOf, rowsOf, type Diff, type Row, type Token } from "./words.ts";

/** A paragraph of one version: its element, the looks of its runs, and what its objects are. */
export interface Version {
  readonly n: Named;
  readonly el: number;
  /** The paragraphs of a group, this one first: one that a side cut in two, or two that it made one. */
  readonly group?: readonly number[];
  readonly part: PartName;
  /** The look of a run by its element. */
  readonly look: (run: number) => Look;
  readonly own: Look;
  /** The look of words of a character style, and of the paragraph, that set nothing themselves: in a style, or its own. */
  readonly plain: (pStyle: string | null, rStyle: string | null) => Look;
  /** What an object looks like beside that: its size, what is cut off it, how it is turned, its words for the blind. */
  readonly shape: (xml: string, anew: boolean) => string;
  /** What an object is, so that another picture reads otherwise. */
  readonly object: (xml: string, key: string) => string;
  /** A comment's or a bookmark's mark as all three versions call it; null for one that only this one has. */
  readonly mark: (a: Extract<Atom, { k: "mark" }>) => string | null;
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
}
export interface MergedParagraph {
  /** The paragraph as `now` holds it then; null where nothing of it changes. */
  readonly xml: string | null;
  readonly clash: boolean;
  /** Whose words stand in its clashes, where it is one side's in all of them; null where nothing tells but the caller. */
  readonly stands: "theirs" | "now" | null;
  /** What of it Word keeps no tracked change of. */
  readonly untracked: readonly string[];
}

export const DECIDED = "what was decided of a tracked change";
const runEl = (r: Run): number => Number(r.key.slice(r.key.indexOf(":") + 1));
const boxKey = (a: Atom): string => boxesOf(a).map((w) => w.name).join("|");
const NO_LOOK: Look = new Map();

/** `base` null: a line that both sides put in, each its own way. */
export function mergedParagraph(base: Version | null, theirs: Version, now: Version, carry: Carrying, ask: Asking): MergedParagraph {
  const row = (v: Version, side: string) =>
    rowsOf((v.group ?? [v.el]).map((el) => ({ atoms: atomsOf(v.n, el, side), end: { k: "split" as const, p: paraOf(v.n, el), chain: [] } })), (a) => v.object(a.xml, a.key));
  const [B, T, N] = [base === null ? { tokens: [], tail: [] } : row(base, "b"), row(theirs, "t"), row(now, "n")];
  const three = threeOf(B.tokens, T.tokens, N.tokens);
  const { toTheirs, toNow } = three;
  const { only, stamp } = ask;
  const revised = (some: readonly Token[], from: number, to: number): boolean =>
    only === null || some.slice(from, to).some((t) => t.atoms.some((a) => revsOf(a).some((w) => only.has(w.rev?.id ?? ""))));
  const inBase = new Map<number, number>();
  toNow.at.forEach((k, i) => void (k >= 0 && inBase.set(k, i)));
  /** Whether `now` struck a word of `base`, or decided a change that it stands in. */
  const turned = (k: number): boolean => {
    const [b, n] = [B.tokens[inBase.get(k) ?? -1]?.atoms[0], N.tokens[k]?.atoms[0]];
    return b !== undefined && n !== undefined && revsKey(b) !== revsKey(n);
  };
  /** Whether `theirs` decided a change that a word of `base` stands in, and the word stays. */
  const decided = (i: number): boolean => {
    const [b, t] = [B.tokens[i]?.atoms[0], T.tokens[toTheirs.at[i] ?? -1]?.atoms[0]];
    if (b === undefined || t === undefined || (only !== null && !revsOf(b).some((w) => only.has(w.rev?.id ?? "")))) return false;
    return revsOf(t).length < revsOf(b).length;
  };
  const plan = planOf(three, { theirs: T.tokens, now: N.tokens }, ask.prefer, (e) => revised(B.tokens, e.from, e.to) || revised(T.tokens, e.a, e.b), turned, decided);
  // Words written in a line that `theirs` struck whole, pending: they stand, and whoever decides that sees it.
  const strikes = (v: Version): boolean => paraOf(v.n, v.el).mark?.kind === "del";
  let clash = plan.clashes.length > 0 || (base !== null && toNow.edits.length > 0 && strikes(theirs) && !strikes(base) && !strikes(now));
  const stands = plan.clashes.length > 0 && plan.clashes.every((x) => x === plan.clashes[0]) ? (plan.clashes[0] ?? null) : null;
  let changed = plan.gone.size > 0 || plan.put.size > 0;
  const untracked = new Set<string>();

  const dress = new Dress(theirs, now, carry, ask);
  const { boxes } = dress;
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
  const [pt, pn] = [paraOf(theirs.n, theirs.el), paraOf(now.n, now.el)];
  const pb = base === null ? pt : paraOf(base.n, base.el);
  let { pPr } = pn;
  const markOf = (x: string): string => propsIn(x).find((q) => q.name === "w:rPr")?.xml ?? "";
  /** Tracked changes of the paragraph's look, and of its mark's, that `theirs` made or decided. */
  const [ownDecided, markDecided] = [decidedIn(pb.pPr, pt.pPr, only), decidedIn(markOf(pb.pPr), markOf(pt.pPr), only)];
  for (const kind of ["ins", "del", "moveFrom", "moveTo"]) markDecided.delete(`w:${kind}`);
  if (base !== null && (only === null || ownDecided.size > 0)) {
    const turns = turnsOf(base.own, theirs.own).filter((t) => !ask.habit(t));
    const p = patched("pPr", { base: pb.pPr, theirs: pt.pPr, now: pPr }, new Set([...elementsOf("pPr", turns), ...ownDecided]), ask.prefer, dress.mapped);
    if (p.clash) clash = true;
    let xml = p.xml;
    if (!p.clash) xml = outright("pPr", xml, turns, now.plain(styleIn(xml), null));
    // The mark of a paragraph with no words gives it its height.
    const size = turns.filter((t) => t.name === "size" && t.now !== null);
    if (size.length > 0) {
      const m = patched("rPr", { base: markOf(pb.pPr), theirs: markOf(pt.pPr), now: markOf(xml) }, elementsOf("rPr", size), ask.prefer, dress.mapped);
      const rPr = outright("rPr", m.xml, size, now.plain(styleIn(xml), null));
      if (rPr !== markOf(xml)) xml = rPr === "" ? wrapped("pPr", propsIn(xml).filter((q) => q.name !== "w:rPr"), xml) : withProp("pPr", xml, { name: "w:rPr", xml: rPr });
    }
    dress.style = styleIn(xml);
    if (xml !== pPr) pPr = stamp === null || ownDecided.size > 0 ? xml : recordedPara(pPr, xml, stamp, () => carry.next());
  }
  if (base !== null && markDecided.size > 0) {
    const [x, y] = [markOf(pb.pPr), markOf(pt.pPr)];
    const all = [...propsIn(x), ...propsIn(y)].map((q) => q.name).filter((name) => !/^w:(?:ins|del|moveFrom|moveTo)$/u.test(name));
    const m = patched("rPr", { base: x, theirs: y, now: markOf(pPr) }, new Set(all), ask.prefer, dress.mapped);
    if (m.clash) clash = true;
    if (m.changed) pPr = m.xml === "" ? wrapped("pPr", propsIn(pPr).filter((q) => q.name !== "w:rPr"), pPr) : withProp("pPr", pPr, { name: "w:rPr", xml: m.xml });
  }
  if (ownDecided.size + markDecided.size > 0) untracked.add(DECIDED);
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

  /** The words `theirs` put in, each like the words beside it there where those are alike. */
  const brought = (a: number, b: number): Atom[][] => {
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
  const joins = base !== null && ((theirs.group?.length ?? 1) < (base.group?.length ?? 1) || styleIn(pb.pPr) !== styleIn(pt.pPr));
  const out: Atom[] = [];
  /** What of it is not as `now` had it. */
  const news = new Set<Atom>();
  /** Where in `out` each token of `theirs` stands. */
  const stand: { readonly j: number; readonly from: number; readonly to: number }[] = [];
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
    if (b === undefined || t === undefined || (toNow.at[i] ?? -1) >= 0 || revsKey(b) === revsKey(t) || B.tokens[i]?.key.trim() === "") return;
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
      if (name === null || !shifted.has(name)) return true;
      waits.set(name, a);
      return false;
    });
  const theirsOf = new Map([...kept].map(([j, k]) => [k, j] as const));
  N.tokens.forEach((token, k) => {
    out.push(...staying(token.marks));
    lay(k);
    const j = plan.gone.has(k) ? undefined : theirsOf.get(k);
    if (j !== undefined) stand.push({ j, from: out.length, to: out.length + token.atoms.length });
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
    if (b === undefined || t === undefined) return void out.push(...token.atoms);
    // A field that counts and shows another number in `now` than it did is counted anew, whatever `theirs` tracked in it.
    const counted = [b, t].some(isMixed) && lettersOf(b) !== lettersOf(token);
    const states = counted ? ["", "", ""] : [b, t, token].map(stateOf);
    const linked = base !== null && b.atoms[0] !== undefined && t.atoms[0] !== undefined && (boxKey(b.atoms[0]) !== boxKey(t.atoms[0]) || linkOf(lookAt(base, b.atoms[0]), base, b.atoms[0]) !== linkOf(lookAt(theirs, t.atoms[0]), theirs, t.atoms[0]));
    const both = states[0] !== states[1] && states[1] !== states[2] && states[0] !== states[2];
    const link = (v: Version, a: Atom | undefined): string => (a === undefined ? "" : linkOf(lookAt(v, a), v, a));
    const bothLink = linked && base !== null && link(now, token.atoms[0]) !== link(base, b.atoms[0]) && link(now, token.atoms[0]) !== link(theirs, t.atoms[0]);
    if (both || bothLink) clash = true;
    const partly = revsOf(t.atoms[0] as Atom).some((w) => broken.has(w.key));
    if (partly && states[0] !== states[1]) clash = true;
    const decided = !partly && !plan.held.has(k) && !(both && ask.prefer === "now") && states[0] !== states[1] && states[1] !== states[2] && (only === null || [b, t].some((x) => x.atoms.some((a) => revsOf(a).some((w) => only.has(w.rev?.id ?? "")))));
    // A field that was struck is written in other marks than one that stands, and one that counts can show its old number
    // struck beside the new one: it comes as it is there.
    if (decided && (b.atoms.length !== t.atoms.length || [b, t].some(isMixed))) {
      changed = true;
      out.push(...dress.brought([t], null, null, true).flat());
      return;
    }
    token.atoms.forEach((a, c) => {
      const [x, y] = [b.atoms[c], t.atoms[c]];
      let made: Atom = a;
      if (y !== undefined && decided && revsOf(b.atoms[0] as Atom).length > revsOf(t.atoms[0] as Atom).length) untracked.add(DECIDED);
      if (y !== undefined && decided) made = { ...made, chain: [...boxesOf(made), ...revsOf(y).map((w) => revsOf(a).find((own) => markKey(own.rev) === markKey(w.rev)) ?? dress.revision(w.key, w.name, w.rev as Rev))] };
      if (y !== undefined && linked && only === null && !(bothLink && ask.prefer === "now")) untracked.add("a link or a control");
      if (y !== undefined && linked && only === null && !(bothLink && ask.prefer === "now")) made = { ...made, chain: [...dress.chained({ ...y, chain: boxesOf(y) } as Atom), ...revsOf(made)] };
      if (base !== null && x !== undefined && y !== undefined && made.k !== "split" && made.run !== null && x.k !== "split" && y.k !== "split" && x.run !== null && y.run !== null && (only === null || decidedIn(x.run.rPr, y.run.rPr, only).size > 0)) {
        if (decidedIn(x.run.rPr, "").size > decidedIn(y.run.rPr, "").size) untracked.add(DECIDED);
        const run = joins && x.run.rPr !== y.run.rPr ? dress.runJoined(made.run, x.run.rPr, y.run.rPr, ask.prefer) : dress.runAs(made.run, { rPr: x.run.rPr, look: lookAt(base, x) }, { rPr: y.run.rPr, look: lookAt(theirs, y) }, ask.prefer);
        if (run !== made.run) made = { ...made, run } as Atom;
      }
      if (x?.k === "item" && y?.k === "item" && made.k === "item" && only === null) {
        const [p, q, r] = [x, y, made].map((o) => now.shape(o.xml, ask.anew)) as [string, string, string];
        if (p !== q && q !== r && !(ask.anew && [p, q].includes(""))) {
          if (p !== r) clash = true;
          if (p === r || ask.prefer === "theirs") untracked.add("a picture's size");
          if (p === r || ask.prefer === "theirs") made = { ...made, xml: carry.piece(y.xml, theirs.n, theirs.part, now.part) };
        }
      }
      if (made !== a) changed = news.add(made).size > 0;
      out.push(made);
    });
  });
  lay(N.tokens.length);
  out.push(...staying(N.tail));
  const lost = base === null || only !== null ? new Map<string, string>() : lostBookmarks(base, T, carry);
  const marks = marksOf(T).flatMap(({ atom, before }): Placed[] => {
    const name = theirs.mark(atom) ?? "";
    const own = waits.get(name);
    if (own !== undefined) return [{ atom: own, before, ...around(name) }];
    const id = atom.kind === "bookmark" ? lost.get(atom.id ?? "") : undefined;
    if (id !== undefined) return [{ atom: { ...atom, id, xml: atom.xml.replace(/(\sw:id=)"[^"]*"/u, `$1"${id}"`), chain: [] }, before }];
    return dress.remarks([atom]).map((made) => ({ atom: made, before }));
  });
  if (marks.length > 0) changed = true;
  place(out, stand, marks);

  const marked = markKey(pb.mark) !== markKey(pt.mark) && markKey(pt.mark) !== markKey(pn.mark) && (only === null || only.has(pb.mark?.id ?? "") || only.has(pt.mark?.id ?? ""));
  if (marked) pPr = withMark(pPr, pt.mark, () => carry.next());
  if (dress.clash) clash = true;
  if (pPr !== pn.pPr) changed = true;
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
  // What came goes into the run beside it where they differ in the number of a tracked change of look alone.
  const like = (r: Run): string => r.rPr.replace(/(<w:rPrChange\b[^>]*?\sw:id=)"[^"]*"/gu, "$1");
  for (let i = 1; i < out.length; i++) {
    const [a, b] = [out[i - 1] as Atom, out[i] as Atom];
    if (a.k !== "char" || b.k !== "char" || a.run.key === b.run.key || a.run.rPr === b.run.rPr || !(news.has(a) || news.has(b)) || like(a.run) !== like(b.run)) continue;
    if (news.has(b)) news.add((out[i] = { ...b, run: a.run }));
    else for (let k = i - 1; k >= 0 && news.has(out[k] as Atom) && (out[k] as { run?: Run }).run?.key === a.run.key; k--) out[k] = { ...(out[k] as typeof a), run: b.run };
  }
  // A mark between words of one change is in it with them: outside, it would cut the change in two.
  for (let i = 1; i < out.length - 1; i++) {
    const a = out[i] as Atom;
    if (a.k !== "mark" || a.chain.length > 0) continue;
    const next = out.slice(i + 1).find((x) => x.k !== "mark")?.chain ?? [];
    const before = out[i - 1]?.chain ?? [];
    if (before.length > 0 && before.length === next.length && before.every((w, d) => w === next[d] || w.key === next[d]?.key)) out[i] = { ...a, chain: before };
  }
  const writer = new Writer({ next: () => carry.next() });
  // Of a group, what holds the last words has the properties of the last paragraph, or of the first where that is left alone.
  const cut = out.some((a) => a.k === "split");
  const last = now.group === undefined || !cut ? { ...pn, pPr } : paraOf(now.n, now.group.at(-1) ?? now.el);
  // Of a paragraph that `theirs` cut, each piece has the name it has there: the one that kept `now`'s keeps it.
  const pieces = now.group === undefined && theirs.group !== undefined ? theirs.group.map((el) => idOf(paraOf(theirs.n, el).open)) : [];
  const own = pieces.findIndex((id) => id !== "" && id === idOf(pn.open));
  if (own >= 0 && out.filter((a) => a.k === "split").length === pieces.length - 1) {
    let k = 0;
    const open = (at: number): string => (at === own ? pn.open : carry.opening(paraOf(theirs.n, theirs.group?.[at] ?? theirs.el).open));
    out.forEach((a, i) => {
      if (a.k === "split") out[i] = { ...a, p: { ...a.p, open: open(k++) } };
    });
    return { xml: apart(writer.paragraphs(out, { ...last, open: open(k) }), () => carry.next()), clash, stands, untracked: [...untracked] };
  }
  return { xml: apart(writer.paragraphs(out, last), () => carry.next()), clash, stands, untracked: [...untracked] };
}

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
/** The bookmarks round words of `theirs` that neither other file has, by their ids there with new ones: whoever changed the words let them go. */
function lostBookmarks(base: Version, T: Row, carry: Carrying): Map<string, string> {
  const all = marksOf(T).map(({ atom }) => atom);
  const out = new Map<string, string>();
  for (const { id, xml } of all) {
    const name = xml.startsWith("<w:bookmarkStart") ? /\sw:name="([^"]*)"/u.exec(xml)?.[1] : undefined;
    if (id === null || name === undefined || name === "_GoBack" || !all.some((x) => x.id === id && x.xml.startsWith("<w:bookmarkEnd"))) continue;
    if (!base.n.t.source.includes(` w:name="${name}"`) && carry.takesBookmark(name)) out.set(id, String(carry.next()));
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
  const began = new Map<string | null, number>();
  const at = marks.map(({ atom, before, least: first = out.length, most: end = 0 }, order) => {
    const next = stand.filter((x) => x.j >= before).reduce((least, x) => Math.min(least, x.from), first);
    const last = stand.filter((x) => x.j < before).reduce((most, x) => Math.max(most, x.to), end);
    const id = atom.k === "mark" ? `${String(atom.kind === "bookmark")} ${atom.id ?? ""}` : null;
    if (opens(atom)) began.set(id, next);
    return { atom, order, at: opens(atom) ? next : Math.max(last, began.get(id) ?? 0) };
  });
  for (const { atom, at: to } of at.sort((x, y) => y.at - x.at || y.order - x.order)) out.splice(to, 0, atom);
}

/** Whether some of a field stands in another tracked change than the rest: its number, struck and written anew. */
const isMixed = ({ key, atoms }: Token): boolean => key.startsWith("⟦field ") && new Set(atoms.map(revsKey)).size > 1;
const lettersOf = ({ atoms }: Token): string => atoms.map((a) => (a.k === "char" ? a.ch : "")).join("");
/** The tracked changes that a word or a field stands in, or that stand in it. */
const stateOf = (t: Token): string => (isMixed(t) ? t.atoms.map(revsKey).filter((x, k, all) => x !== all[k - 1]).join("\u0003") : t.atoms[0] === undefined ? "" : revsKey(t.atoms[0]));

const lookAt = (v: Version, a: Atom): Look => (a.k === "split" || a.run === null ? NO_LOOK : v.look(runEl(a.run)));
/** The first run whose words show a look, which a field's code has not. */
const firstRun = (v: Version, tokens: readonly Token[]): Run | null => {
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
    return p.changed ? { ...n, key: `${n.key}/joined ${to}`, rPr: p.xml } : n;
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
    const runOf = (r: Run): Run =>
      beside === null || like === null
        ? { ...r, key: `t|${r.key}`, open: "<w:r>", rPr: this.mapped({ name: "w:rPr", xml: r.rPr }) }
        : this.runAs(like, { rPr: beside.run.rPr, look: beside.look }, { rPr: r.rPr, look: this.#theirs.look(runEl(r)) }, "theirs", null);
    return tokens.map((t) =>
      t.atoms.flatMap((x): Atom[] => {
        if (x.k === "mark") return [];
        if (x.k === "split") {
          const own = paraOf(this.#now.n, this.#now.el);
          const plain = wrapped("pPr", propsIn(own.pPr).filter((p) => p.name !== "w:sectPr" && p.name !== "w:pPrChange"), own.pPr);
          const mark = this.#ask.stamp === null ? null : { kind: "ins" as const, author: this.#ask.stamp.author, date: this.#ask.stamp.date, id: "" };
          return [{ ...x, chain: [], p: { ...own, open: "<w:p>", pPr: mark === null ? plain : withMark(plain, mark, () => this.#carry.next()) } }];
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
  const rPr = propsIn(pPr).find((p) => p.name === "w:rPr");
  const kept = propsIn(rPr?.xml ?? "").filter((p) => !/^w:(?:ins|del|moveFrom|moveTo)$/u.test(p.name));
  const mark = rev === null ? [] : [{ name: `w:${rev.kind}`, xml: `<w:${rev.kind} w:id="${String(next())}" w:author="${escaped(rev.author)}" w:date="${escaped(rev.date)}"/>` }];
  const props = [...mark, ...kept];
  if (props.length === 0) return wrapped("pPr", propsIn(pPr).filter((p) => p.name !== "w:rPr"), pPr);
  return withProp("pPr", pPr, { name: "w:rPr", xml: `<w:rPr>${props.map((p) => p.xml).join("")}</w:rPr>` });
}
export const escaped = (s: string): string => s.replace(/&/gu, "&amp;").replace(/</gu, "&lt;").replace(/"/gu, "&quot;");

/** A paragraph's markup with an id of its own for each run's tracked change of format. */
function apart(xml: string, next: () => number): string {
  const had = new Set<string>();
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
function recordedPara(was: string, now: string, stamp: TurnStamp, next: () => number): string {
  if (now.includes("<w:pPrChange")) return now;
  const old = propsIn(was).filter((p) => p.name !== "w:rPr" && p.name !== "w:sectPr");
  const xml = `<w:pPrChange w:id="${String(next())}" w:author="${escaped(stamp.author)}" w:date="${escaped(stamp.date)}"><w:pPr>${old.map((p) => p.xml).join("")}</w:pPr></w:pPrChange>`;
  return `${now === "" ? "<w:pPr>" : now.replace(/<\/w:pPr>$/u, "")}${xml}</w:pPr>`;
}
export { lookKey };
