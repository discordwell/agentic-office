// One paragraph in three versions made one: what `theirs` did to its words, to their looks, to the tracked changes and
// links they stand in, and to the paragraph's own look, put onto `now`'s, whose every other run stays as it is.
import type { TurnStamp } from "@agentic-office/types";
import type { PartName } from "@agentic-office/types";
import { atomsOf, paraOf, type Atom, type Rev, type Run, type Wrap } from "../bring/atoms.ts";
import { Writer } from "../bring/emit.ts";
import { keyOf as lookKey, turnsOf, type Look, type Turn } from "../compare/look.ts";
import type { Named } from "../wml/index.ts";
import type { Carrying } from "./carry.ts";
import { elementsOf, outright, patched, propsIn, withProp, wrapped, type Prop } from "./props.ts";
import { boxesOf, diffOf, ENDS, planOf, revsKey, revsOf, rowOf, rowsOf, type Token } from "./words.ts";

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
}
export interface MergedParagraph {
  /** The paragraph as `now` holds it then; null where nothing of it changes. */
  readonly xml: string | null;
  readonly clash: boolean;
  readonly beside: boolean;
  /** What of it Word keeps no tracked change of. */
  readonly untracked: readonly string[];
}

const runEl = (r: Run): number => Number(r.key.slice(r.key.indexOf(":") + 1));
const boxKey = (a: Atom): string => boxesOf(a).map((w) => w.name).join("|");
const NO_LOOK: Look = new Map();

/** `base` null: a line that both sides put in, each its own way. */
export function mergedParagraph(base: Version | null, theirs: Version, now: Version, carry: Carrying, ask: Asking): MergedParagraph {
  const row = (v: Version, side: string) =>
    rowsOf((v.group ?? [v.el]).map((el) => ({ atoms: atomsOf(v.n, el, side), end: { k: "split" as const, p: paraOf(v.n, el), chain: [] } })), (a) => v.object(a.xml, a.key));
  const [B, T, N] = [base === null ? { tokens: [], tail: [] } : row(base, "b"), row(theirs, "t"), row(now, "n")];
  const [toTheirs, toNow] = [diffOf(B.tokens, T.tokens), diffOf(B.tokens, N.tokens)];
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
  const plan = planOf({ base: B.tokens, theirs: T.tokens, now: N.tokens }, toTheirs, toNow, ask.prefer, (e) => revised(B.tokens, e.from, e.to) || revised(T.tokens, e.a, e.b), turned, decided);
  let clash = plan.clashes > 0;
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
  if (only === null && base !== null) {
    const turns = turnsOf(base.own, theirs.own).filter((t) => !ask.habit(t));
    const p = patched("pPr", { base: pb.pPr, theirs: pt.pPr, now: pPr }, elementsOf("pPr", turns), ask.prefer, dress.mapped);
    if (p.clash) clash = true;
    let xml = p.xml;
    if (!p.clash) xml = outright("pPr", xml, turns, now.plain(styleIn(xml), null));
    // The mark of a paragraph with no words gives it its height.
    const size = turns.filter((t) => t.name === "size" && t.now !== null);
    if (size.length > 0) {
      const mark = (x: string): string => propsIn(x).find((q) => q.name === "w:rPr")?.xml ?? "";
      const m = patched("rPr", { base: mark(pb.pPr), theirs: mark(pt.pPr), now: mark(xml) }, elementsOf("rPr", size), ask.prefer, dress.mapped);
      const rPr = outright("rPr", m.xml, size, now.plain(styleIn(xml), null));
      if (rPr !== mark(xml)) xml = rPr === "" ? wrapped("pPr", propsIn(xml).filter((q) => q.name !== "w:rPr"), xml) : withProp("pPr", xml, { name: "w:rPr", xml: rPr });
    }
    dress.style = styleIn(xml);
    if (xml !== pPr) pPr = stamp === null ? xml : recordedPara(pPr, xml, stamp, () => carry.next());
  }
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
  const brought = (a: number, b: number): Atom[] => {
    let near = -1;
    for (let d = 1; near < 0 && (a - d >= 0 || b - 1 + d < T.tokens.length); d++) near = kept.has(a - d) ? a - d : kept.has(b - 1 + d) ? b - 1 + d : -1;
    // Told from the look the words beside them had, so that what `theirs` changed on both is on the new ones too.
    const [beside, like] = near < 0 ? [firstRun(base === null ? T.tokens : B.tokens), firstRun(N.tokens)] : [firstRun(B.tokens.slice(older.get(near))), firstRun(N.tokens.slice(kept.get(near)))];
    return dress.brought(T.tokens.slice(a, b), beside === null ? null : { run: beside, look: (base ?? theirs).look(runEl(beside)) }, like);
  };

  const out: Atom[] = [];
  const lay = (k: number): void => {
    for (const [a, b] of plan.put.get(k) ?? []) out.push(...brought(a, b));
  };
  /** The changes of `theirs` over words some of which `now` took out or wrote anew: they would hold the rest alone. */
  const broken = new Set<string>();
  toTheirs.at.forEach((j, i) => {
    const [b, t] = [B.tokens[i]?.atoms[0], T.tokens[j]?.atoms[0]];
    if (b === undefined || t === undefined || (toNow.at[i] ?? -1) >= 0 || revsKey(b) === revsKey(t) || B.tokens[i]?.key.trim() === "") return;
    for (const w of revsOf(t)) broken.add(w.key);
  });
  /** By token of `now`, the marks of new comments that `theirs` has before what is that token there. */
  const remarks = new Map<number, Atom[]>();
  for (const [k, j] of objects) plan.put.set(k, (plan.put.get(k) ?? []).filter(([a, b]) => a !== j || b !== j + 1));
  const inserted = new Set([...plan.put.values()].flat().flatMap(([a, b]) => Array.from({ length: b - a }, (_, k) => a + k)));
  let waiting: Atom[] = [];
  T.tokens.forEach((t, j) => {
    if (inserted.has(j)) return;
    waiting.push(...dress.remarks(t.marks));
    const k = kept.get(j);
    if (k === undefined || plan.gone.has(k)) return;
    remarks.set(k, [...(remarks.get(k) ?? []), ...waiting]);
    waiting = [];
  });
  const tail = [...waiting, ...dress.remarks(T.tail)];
  if (remarks.values().some((some) => some.length > 0) || tail.length > 0) changed = true;
  N.tokens.forEach((token, k) => {
    out.push(...token.marks);
    lay(k);
    out.push(...(remarks.get(k) ?? []));
    const i = inBase.get(k) ?? -1;
    const [object, to] = [token.atoms[0], T.tokens[objects.get(k) ?? -1]?.atoms[0]];
    if (object?.k === "item" && to?.k === "item") return untracked.add("the words of a text box or an equation"), void out.push({ ...object, xml: carry.piece(to.xml, theirs.n, theirs.part, now.part) });
    if (plan.gone.has(k)) {
      const pending = B.tokens[i]?.atoms.some((a) => revsOf(a).length > 0) === true;
      const own = token.atoms.some((a) => revsOf(a).some((w) => w.rev?.kind === "ins" && w.rev.author === stamp?.author));
      if (stamp !== null && token.key === ENDS) {
        const [end] = token.atoms;
        if (end?.k === "split") out.push({ ...end, p: { ...end.p, pPr: withMark(end.p.pPr, { kind: "del", author: stamp.author, date: stamp.date, id: "" }, () => carry.next()) } });
      } else if (stamp !== null && !pending && !own) out.push(...token.atoms.map((a) => (revsOf(a).some((w) => w.rev?.kind === "del") ? a : { ...a, chain: [...a.chain, ...dress.mine("del")] })));
      return;
    }
    const [b, t] = [B.tokens[i], T.tokens[i < 0 ? -1 : (toTheirs.at[i] ?? -1)]];
    if (b === undefined || t === undefined) return void out.push(...token.atoms);
    const states = b.atoms[0] !== undefined && t.atoms[0] !== undefined && token.atoms[0] !== undefined ? [revsKey(b.atoms[0]), revsKey(t.atoms[0]), revsKey(token.atoms[0])] : ["", "", ""];
    const linked = base !== null && b.atoms[0] !== undefined && t.atoms[0] !== undefined && (boxKey(b.atoms[0]) !== boxKey(t.atoms[0]) || linkOf(lookAt(base, b.atoms[0]), base, b.atoms[0]) !== linkOf(lookAt(theirs, t.atoms[0]), theirs, t.atoms[0]));
    const both = states[0] !== states[1] && states[1] !== states[2] && states[0] !== states[2];
    const link = (v: Version, a: Atom | undefined): string => (a === undefined ? "" : linkOf(lookAt(v, a), v, a));
    const bothLink = linked && base !== null && link(now, token.atoms[0]) !== link(base, b.atoms[0]) && link(now, token.atoms[0]) !== link(theirs, t.atoms[0]);
    if (both || bothLink) clash = true;
    const partly = revsOf(t.atoms[0] as Atom).some((w) => broken.has(w.key));
    if (partly && states[0] !== states[1]) clash = true;
    const decided = !partly && !(both && ask.prefer === "now") && states[0] !== states[1] && states[1] !== states[2] && (only === null || [...revsOf(b.atoms[0] as Atom), ...revsOf(t.atoms[0] as Atom)].some((w) => only.has(w.rev?.id ?? "")));
    token.atoms.forEach((a, c) => {
      const [x, y] = [b.atoms[c], t.atoms[c]];
      let made: Atom = a;
      if (y !== undefined && decided && revsOf(b.atoms[0] as Atom).length > revsOf(t.atoms[0] as Atom).length) untracked.add("what was decided of a tracked change");
      if (y !== undefined && decided) made = { ...made, chain: [...boxesOf(made), ...revsOf(y).map((w) => dress.revision(w.key, w.name, w.rev as Rev))] };
      if (y !== undefined && linked && only === null && !(bothLink && ask.prefer === "now")) untracked.add("a link or a control");
      if (y !== undefined && linked && only === null && !(bothLink && ask.prefer === "now")) made = { ...made, chain: [...dress.chained({ ...y, chain: boxesOf(y) } as Atom), ...revsOf(made)] };
      if (base !== null && x !== undefined && y !== undefined && only === null && made.k !== "split" && made.run !== null && x.k !== "split" && y.k !== "split" && x.run !== null && y.run !== null) {
        const run = dress.runAs(made.run, { rPr: x.run.rPr, look: lookAt(base, x) }, { rPr: y.run.rPr, look: lookAt(theirs, y) }, ask.prefer);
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
      if (made !== a) changed = true;
      out.push(made);
    });
  });
  lay(N.tokens.length);
  out.push(...tail, ...N.tail);

  const marked = markKey(pb.mark) !== markKey(pt.mark) && markKey(pt.mark) !== markKey(pn.mark) && (only === null || only.has(pb.mark?.id ?? "") || only.has(pt.mark?.id ?? ""));
  if (marked) pPr = withMark(pPr, pt.mark, () => carry.next());
  if (dress.clash) clash = true;
  if (pPr !== pn.pPr) changed = true;
  if (!changed) return { xml: null, clash, beside: plan.beside, untracked: [] };
  const writer = new Writer({ next: () => carry.next() });
  // Of a group, what holds the last words has the properties of the last paragraph, or of the first where that is left alone.
  const cut = out.some((a) => a.k === "split");
  const last = now.group === undefined || !cut ? { ...pn, pPr } : paraOf(now.n, now.group.at(-1) ?? now.el);
  return { xml: apart(writer.paragraphs(out, last), () => carry.next()), clash, beside: plan.beside, untracked: [...untracked] };
}

const lookAt = (v: Version, a: Atom): Look => (a.k === "split" || a.run === null ? NO_LOOK : v.look(runEl(a.run)));
const firstRun = (tokens: readonly Token[]): Run | null => {
  for (const t of tokens) for (const a of t.atoms) if ((a.k === "char" || a.k === "item") && a.run !== null) return a.run;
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
    if (turns.length === 0) return n;
    const key = [n.key, from.rPr, to.rPr, prefer, stamp === null].join("\u0000");
    const had = this.#runs.get(key);
    if (had !== undefined) return had;
    const p = patched("rPr", { base: from.rPr, theirs: to.rPr, now: n.rPr }, elementsOf("rPr", turns), prefer, this.mapped);
    if (p.clash) this.clash = true;
    const rStyle = /<w:rStyle\s+w:val="([^"]*)"/u.exec(p.xml)?.[1] ?? null;
    const xml = p.clash ? p.xml : outright("rPr", p.xml, turns, this.#now.plain(this.style, rStyle));
    const made = xml === n.rPr ? n : { ...n, key: `${n.key}/${String(this.#runs.size)}`, rPr: stamp === null ? xml : recorded(n.rPr, xml, stamp, () => this.#carry.next()) };
    this.#runs.set(key, made);
    return made;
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
  /** Words of `theirs`: `beside` is a run whose look they are told from, and `like` what that run is in `now`. */
  brought(tokens: readonly Token[], beside: { readonly run: Run; readonly look: Look } | null, like: Run | null): Atom[] {
    const runOf = (r: Run): Run =>
      beside === null || like === null
        ? { ...r, key: `t|${r.key}`, open: "<w:r>", rPr: this.mapped({ name: "w:rPr", xml: r.rPr }) }
        : this.runAs(like, { rPr: beside.run.rPr, look: beside.look }, { rPr: r.rPr, look: this.#theirs.look(runEl(r)) }, "theirs", null);
    return tokens.flatMap((t) => [
      ...this.remarks(t.marks),
      ...t.atoms.flatMap((x): Atom[] => {
        if (x.k === "mark") return [];
        if (x.k === "split") {
          const own = paraOf(this.#now.n, this.#now.el);
          const plain = wrapped("pPr", propsIn(own.pPr).filter((p) => p.name !== "w:sectPr" && p.name !== "w:pPrChange"), own.pPr);
          const mark = this.#ask.stamp === null ? null : { kind: "ins" as const, author: this.#ask.stamp.author, date: this.#ask.stamp.date, id: "" };
          return [{ ...x, chain: [], p: { ...own, open: "<w:p>", pPr: mark === null ? plain : withMark(plain, mark, () => this.#carry.next()) } }];
        }
        const chain = [...this.chained(x), ...(revsOf(x).length === 0 ? this.mine("ins") : [])];
        if (x.k === "char") return [{ ...x, chain, run: runOf(x.run) }];
        return [{ ...x, chain, xml: this.#carry.piece(x.xml, this.#theirs.n, this.#theirs.part, this.#now.part), run: x.run === null ? null : runOf(x.run) }];
      }),
    ]);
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
  const [beside, run] = [firstRun(L.tokens), firstRun(N.tokens)];
  // What the program did to the line beside it is its doing here too; what the new line has beyond that is the line's own.
  const there = firstRun(rowOf(atomsOf(likeThere.n, likeThere.el, "h"), (a) => likeThere.object(a.xml, a.key)).tokens);
  const did = new Set([...turnsOf(like.own, likeThere.own), ...(beside === null || there === null ? [] : turnsOf(like.look(runEl(beside)), likeThere.look(runEl(there))))].map(turnKey));
  const ask = { habit: (t: Turn): boolean => asked.habit(t) && did.has(turnKey(t)) };
  // One that ends a section comes as it is, with its pages and heads.
  if (paraOf(made.n, made.el).pPr.includes("<w:sectPr")) return null;
  if ((M.tokens.length > 0 && (beside === null || run === null)) || [...M.tokens.flatMap((t) => t.marks), ...M.tail].some((a) => a.k === "mark" && a.kind === "bookmark")) return null;
  const dress = new Dress(made, now, carry, { ...ask, stamp: null });
  dress.style = styleIn(paraOf(now.n, now.el).pPr);
  const atoms = dress.brought(M.tokens, beside === null ? null : { run: beside, look: like.look(runEl(beside)) }, run);
  const [pm, pn] = [paraOf(made.n, made.el), paraOf(now.n, now.el)];
  const turns = turnsOf(like.own, made.own).filter((t) => !ask.habit(t));
  const plain = wrapped("pPr", propsIn(pn.pPr).filter((p) => p.name !== "w:sectPr" && p.name !== "w:pPrChange"), pn.pPr);
  const p = patched("pPr", { base: paraOf(like.n, like.el).pPr, theirs: pm.pPr, now: plain }, elementsOf("pPr", turns), "theirs", dress.mapped);
  const pPr = withMark(outright("pPr", p.xml, turns, now.plain(styleIn(p.xml), null)), pm.mark, () => carry.next());
  const writer = new Writer({ next: () => carry.next() });
  return `${carry.opening(pm.open)}${pPr}${writer.content([...atoms, ...dress.remarks(M.tail)])}</w:p>`;
}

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
